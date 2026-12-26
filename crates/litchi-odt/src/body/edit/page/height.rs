//! Word uses a page margin as the region offset only when the corresponding
//! header or footer has a minimum height. Preserve authored heights.
use super::{Geometry, Ns, P, Result, Splice, invalid, replace};
use crate::body::{edit::rewrite_tag, xml};
use quick_xml::{Reader, name::QName};

pub(super) fn update(
    page: &Geometry<'_>,
    changes: &[(P, String)],
    source: &str,
    edits: &mut Vec<Splice>,
) -> Result<String> {
    let p = &page.prefixes;
    let s = p.prefix(Ns::Style);
    let f = p.prefix(Ns::Fo);
    let mut insert = String::new();
    for (i, (key, kind)) in [(P::Header, "header-style"), (P::Footer, "footer-style")]
        .into_iter()
        .enumerate()
    {
        if !changes.iter().any(|(k, _)| *k == key) {
            continue;
        }
        let [style, properties] = page.region_styles[i];
        let side = [P::Top, P::Bottom][i];
        if changes.iter().any(|(k, _)| *k == side) {
            return Err(invalid("ambiguous ODT region offset"));
        }
        if let Some(tag) = properties {
            if xml::attribute(tag, p, Ns::Fo, "min-height").is_none() {
                let new = rewrite_tag(tag, p, &[(Ns::Fo, "min-height", Some("24pt".into()))]);
                replace(source, edits, tag, new, None);
            }
        } else {
            let prop = format!(r#"<{s}:header-footer-properties {f}:min-height="24pt"/>"#);
            if let Some(tag) = style {
                replace(source, edits, tag, tag.to_owned(), Some(prop));
            } else {
                insert.push_str(&format!("<{s}:{kind}>{prop}</{s}:{kind}>"));
            }
        }
    }
    if !insert.is_empty()
        && let Some(tag) = page.properties
    {
        let mut end = tag.as_ptr() as usize - source.as_ptr() as usize + tag.len();
        if !tag.ends_with("/>") {
            end -= tag.len();
            let mut reader = Reader::from_str(&source[end..]);
            reader
                .read_event()
                .map_err(|_| invalid("invalid ODT page properties"))?;
            reader
                .read_to_end(QName(xml::tag_name(tag).as_bytes()))
                .map_err(|_| invalid("unclosed ODT page properties"))?;
            end += reader.buffer_position() as usize;
        }
        edits.push(Splice {
            range: end..end,
            bytes: std::mem::take(&mut insert),
            start_tag: false,
        });
    }
    Ok(insert)
}

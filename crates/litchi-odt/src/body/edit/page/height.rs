//! Word uses a page margin as the region offset only when the corresponding
//! header or footer has a minimum height. Keep the body boundary fixed
//! by trading the change in offset against the height in twips.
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
        let Some((_, distance)) = changes.iter().find(|(k, _)| *k == key) else {
            continue;
        };
        let [style, properties] = page.region_styles[i];
        let side = [P::Top, P::Bottom][i];
        if changes.iter().any(|(k, _)| *k == side) {
            return Err(invalid("ambiguous ODT region offset"));
        }
        // Writer gives an unspecified region 0.5 cm (283 twips).
        let old = properties.and_then(|tag| xml::attribute(tag, p, Ns::Fo, "min-height"));
        let height = old.as_deref().map(twips).transpose()?.unwrap_or(283.);
        let new = twips(distance)?;
        // Writer starts a page with 2 cm margins when no side or shorthand is present.
        let previous = page
            .get(side)
            .as_deref()
            .map(twips)
            .transpose()?
            .unwrap_or(1134.);
        let remaining = height + previous - new;
        let adjusted = if height < 0. {
            remaining
        } else {
            remaining.max(0.)
        };
        if old.is_some() && height == adjusted {
            continue;
        }
        let value = format!("{}pt", adjusted / 20.);
        if let Some(tag) = properties {
            let new = rewrite_tag(tag, p, &[(Ns::Fo, "min-height", Some(value))]);
            replace(source, edits, tag, new, None);
        } else {
            let prop = format!(r#"<{s}:header-footer-properties {f}:min-height="{value}"/>"#);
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

fn twips(raw: &str) -> Result<f64> {
    use litchi_odf_common::value::{LengthUnit, parse_length};
    let length = parse_length(raw)?;
    let n = if length.unit() == LengthUnit::Pixel {
        length.value() * 15.
    } else {
        length.to_inches()?.value() * 1440.
    };
    if n.abs() > i32::MAX as f64 {
        return Err(invalid("ODT region distance is out of range"));
    }
    Ok(n.round())
}

//! Match the native UTF-16 interval to the editable DrawingML run. The
//! two copies need not have the same run ordinals or even the same text.
use super::super::{DG, DRAWING, GROUP, Position, Site, TableRun};
use super::{
    Event, Reader, Result, attribute_value, invalid, parts, patch, replace_header, unique, wire,
};
use crate::{font::FontCollection, text_edit::TextLanguage};
use litchi_core::xml::escape_xml;
use quick_xml::escape::unescape;

pub(in crate::slide_order::table) fn sync(
    source: &[u8],
    updated: &[u8],
    site: &Site<'_>,
    (row, col): (Position, Position),
    change: &TableRun,
    original: &str,
    fonts: Option<&FontCollection>,
) -> Result<Vec<u8>> {
    let table = site.select(unique(source, &[DRAWING, DG, GROUP])?)?;
    let header = wire::children(table)?
        .next()
        .transpose()?
        .ok_or_else(invalid)?;
    replace_header(updated, site.table.id(), Some(site), &|_| {
        patch(header, None, &|xml| {
            let tr = *parts(xml, "a:tr")?.get(row.get())?;
            let tc = *parts(tr, "a:tc")?.get(col.get())?;
            let body = *parts(tc, "a:txBody")?.first()?;
            let run = matching_run(body, change.range.start, original)?;
            let mut new = run.to_owned();
            if let Some(text) = &change.text {
                let content = text_content(run)?;
                replace(&mut new, run, content, &escape_xml(text));
                if text.is_empty() {
                    new.clear();
                }
            }
            if change.style != Default::default() || change.language.is_some() {
                let props = parts(run, "a:rPr")?;
                let mut reader = Reader::from_str(run);
                reader.read_event().ok()?;
                let first = reader.buffer_position() as usize;
                let old = match props.as_slice() {
                    [] => run.get(first..first)?,
                    [old] if old.as_bytes().as_ptr_range().end <= text_content(run)?.as_ptr() => *old,
                    _ => return None,
                };
                replace(&mut new, run, old, &properties(old, change, fonts)?);
            }
            let mut out = xml.to_owned();
            replace(&mut out, xml, run, &new);
            Some(out)
        }).map_err(|error| match error {
            super::Error::Refused(super::Refusal::UnsupportedElement { .. }) => super::Error::Refused(super::Refusal::UnsupportedElement {
                element: "table run",
                reason: "the editable table copy does not match the native cell run. Save a fresh copy in PowerPoint",
            }),
            other => other,
        })
    })
}

fn replace(out: &mut String, source: &str, part: &str, value: &str) {
    let pos = part.as_ptr() as usize - source.as_ptr() as usize;
    out.replace_range(pos..pos + part.len(), value);
}

fn text_content(run: &str) -> Option<&str> {
    let texts = parts(run, "a:t")?;
    let [text] = texts.as_slice() else {
        return None;
    };
    let mut reader = Reader::from_str(text);
    reader.read_event().ok()?;
    text.get(reader.buffer_position() as usize..)?
        .strip_suffix("</a:t>")
}

fn matching_run<'a>(body: &'a str, start: usize, original: &str) -> Option<&'a str> {
    let mut reader = Reader::from_str(body);
    let mut offset = 0;
    loop {
        let from = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(e) if e.name().as_ref() == b"a:r" => {
                reader.read_to_end(e.name()).ok()?;
                let run = &body[from..reader.buffer_position() as usize];
                let text = unescape(text_content(run)?).ok()?;
                if offset == start && text == original {
                    return Some(run);
                }
                offset += text.encode_utf16().count();
            },
            Event::End(e) if e.name().as_ref() == b"a:p" => offset += 1,
            Event::Empty(e) if e.name().as_ref() == b"a:p" => offset += 1,
            Event::Start(e) | Event::Empty(e) if e.name().as_ref() == b"a:br" => offset += 1,
            Event::Start(e) if e.name().as_ref() == b"a:fld" => return None,
            Event::Eof => return None,
            _ => {},
        }
    }
}

fn attribute(xml: &mut String, name: &str, value: &str) {
    if let Some(range) = attribute_value(xml.as_bytes(), name.as_bytes()) {
        xml.replace_range(range, &escape_xml(value));
    } else {
        let at = xml
            .find([' ', '\r', '\n', '\t', '/', '>'])
            .unwrap_or(xml.len());
        xml.insert_str(at, &format!(" {name}=\"{}\"", escape_xml(value)));
    }
}

fn properties(old: &str, change: &TableRun, fonts: Option<&FontCollection>) -> Option<String> {
    let mut xml = if old.is_empty() {
        "<a:rPr/>".to_owned()
    } else {
        old.to_owned()
    };
    let style = &change.style;
    let cf = &style.character;
    for (name, value) in [("b", cf.bold), ("i", cf.italic)] {
        if let Some(on) = value {
            attribute(&mut xml, name, if on { "1" } else { "0" });
        }
    }
    if let Some(on) = cf.underline {
        attribute(&mut xml, "u", if on { "sng" } else { "none" });
    }
    if let Some(pt) = cf.size {
        attribute(&mut xml, "sz", &(u32::from(pt) * 100).to_string());
    }
    if let Some(n) = style.baseline {
        attribute(&mut xml, "baseline", &(i32::from(n) * 1000).to_string());
    }
    if let Some(lang) = change.language {
        attribute(&mut xml, "lang", TextLanguage::tag(lang.id())?);
    }
    if style.font.is_none() && style.east_asian_font.is_none() && cf.color.is_none() {
        return Some(xml);
    }
    if xml.ends_with("/>") {
        xml.replace_range(xml.len() - 2.., "></a:rPr>");
    }
    for (name, index) in [("a:latin", style.font), ("a:ea", style.east_asian_font)] {
        if let Some(i) = index {
            let face = &fonts?.get(i)?.name;
            let range = child(&xml, name.as_bytes())?;
            let mut tag = if range.is_empty() {
                format!("<{name}/>")
            } else {
                xml[range.clone()].to_owned()
            };
            attribute(&mut tag, "typeface", face);
            xml.replace_range(range, &tag);
        }
    }
    if let Some([r, g, b]) = cf.color {
        let range = child(&xml, b"a:solidFill")?;
        let fill = &xml[range.clone()];
        let rgb = format!("{r:02X}{g:02X}{b:02X}");
        if fill.starts_with("<a:solidFill")
            && let [color] = parts(fill, "a:srgbClr")?.as_slice()
            && let Some(value) = attribute_value(color.as_bytes(), b"val")
        {
            let start = color.as_ptr() as usize - xml.as_ptr() as usize;
            xml.replace_range(start + value.start..start + value.end, &rgb);
        } else {
            xml.replace_range(
                range,
                &format!("<a:solidFill><a:srgbClr val=\"{rgb}\"/></a:solidFill>"),
            );
        }
    }
    Some(xml)
}

// Locate only direct children, in DrawingML character-property order.
// A fill inside the outline or an extension belongs to a different owner.
fn child(xml: &str, wanted: &[u8]) -> Option<std::ops::Range<usize>> {
    fn order(name: &[u8]) -> u8 {
        match name {
            b"a:ln" => 0,
            b"a:solidFill" | b"a:noFill" | b"a:gradFill" | b"a:blipFill" | b"a:pattFill"
            | b"a:grpFill" => 1,
            b"a:latin" => 3,
            b"a:ea" => 4,
            b"a:cs" | b"a:sym" | b"a:hlinkClick" | b"a:hlinkMouseOver" | b"a:rtl" | b"a:extLst" => {
                5
            },
            _ => 2,
        }
    }
    let mut reader = Reader::from_str(xml);
    reader.read_event().ok()?;
    loop {
        let start = reader.buffer_position() as usize;
        let rank = match reader.read_event().ok()? {
            Event::Start(e) => {
                reader.read_to_end(e.name()).ok()?;
                order(e.name().as_ref())
            },
            Event::Empty(e) => order(e.name().as_ref()),
            Event::End(_) => return Some(start..start),
            Event::Eof => return None,
            _ => continue,
        };
        if rank > order(wanted) {
            return Some(start..start);
        }
        if rank == order(wanted) {
            return Some(start..reader.buffer_position() as usize);
        }
    }
}

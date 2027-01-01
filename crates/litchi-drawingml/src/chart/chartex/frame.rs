//! Office chart frames and their compatibility pictures.

use litchi_ooxml_common::{mce::Capabilities, xml::attributes::BytesStartExt as _};
use quick_xml::{NsReader, Reader, XmlVersion, events::Event, name::ResolveResult};
use std::ops::Range;

/// Select Office's chart frame instead of its fallback picture. Funnel
/// requires the second extension, even though the payload still uses cx.
pub fn enable(capabilities: &mut Capabilities) {
    capabilities
        .understand_namespace(super::NAMESPACE)
        .understand_namespace("http://schemas.microsoft.com/office/drawing/2015/9/8/chartex")
        .understand_namespace("http://schemas.microsoft.com/office/drawing/2015/10/21/chartex");
}

/// Expand an active, physical drawing span to include its compatibility
/// picture. Never remove a branch shared with another drawing or text.
#[must_use]
pub fn removal(xml: &[u8], drawing: Range<usize>) -> Option<Range<usize>> {
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut reader = NsReader::from_reader(xml);
    // A text box starts its own story. Its wrapper does not own a chart inside.
    let mut shared = vec![false];
    while origin.offset(reader.buffer_position())? < drawing.start {
        let start = origin.offset(reader.buffer_position())?;
        match reader.read_event().ok()? {
            Event::Start(tag) if tag.local_name().as_ref() == b"txbxContent" => shared.push(false),
            Event::End(tag) if tag.local_name().as_ref() == b"txbxContent" => {
                shared.pop();
            },
            Event::Start(tag) if tag.local_name().as_ref() == b"AlternateContent" => {
                let mc = matches!(reader.resolver().resolve_element(tag.name()).0,
                    ResolveResult::Bound(ns) if ns.as_ref() == litchi_ooxml_common::mce::NAMESPACE.as_bytes());
                let mut rest = reader.clone();
                let content = rest.read_to_end(tag.name()).ok()?;
                let end = origin.offset(rest.buffer_position())?;
                if drawing.start < end {
                    let first = origin.offset(content.start)?;
                    let block = xml.get(first..origin.offset(content.end)?)?;
                    if mc && single_frame(block, drawing.clone(), first) {
                        return Some(start..end);
                    }
                    if let Some(shared) = shared.last_mut() {
                        *shared = true;
                    }
                } else {
                    reader = rest;
                }
            },
            Event::Eof => return None,
            _ => {},
        }
    }
    (shared.last() != Some(&true)).then_some(drawing)
}

/// The compatibility picture of a chart.
pub struct Preview {
    /// The relationship of the picture's image part.
    pub relationship: String,
    /// The name of the picture's frame.
    pub name: String,
    /// The alternative text of the picture's frame.
    pub description: String,
}

/// Find the picture that readers without these charts show in place of the
/// chart with a relationship id. `xml` is the unprocessed part.
#[must_use]
pub fn preview(xml: &[u8], chart: &str) -> Option<Preview> {
    // Parse only the wrappers around matching frames. A document can hold
    // hundreds of charts.
    let text = std::str::from_utf8(xml).ok()?;
    let quoted = [format!("\"{chart}\""), format!("'{chart}'")];
    quoted
        .iter()
        .flat_map(|id| text.match_indices(id.as_str()))
        .find_map(|(at, _)| {
            let tag = text[..at].rfind('<')?;
            let name = text[..tag].rfind("AlternateContent")?;
            let wrapper = text[..name].rfind('<')?;
            (text[tag..at].contains("chart") && !text[wrapper..].starts_with("</"))
                .then(|| wrapper_picture(&xml[wrapper..], chart))?
        })
}

fn wrapper_picture(xml: &[u8], chart: &str) -> Option<Preview> {
    let mut reader = Reader::from_reader(xml);
    let mut wrappers = Vec::new();
    let mut fallback: Option<Preview> = None;
    loop {
        let event = reader.read_event().ok()?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let attribute = |local: &[u8]| {
                    tag.checked_attributes()
                        .flatten()
                        .find(|a| a.key.local_name().as_ref() == local)
                        .and_then(|a| {
                            a.normalized_value(XmlVersion::Explicit1_0)
                                .ok()
                                .map(|v| v.into_owned())
                        })
                };
                let local = tag.local_name();
                match (local.as_ref(), &mut fallback) {
                    (b"docPr" | b"cNvPr", Some(found)) if found.name.is_empty() => {
                        found.name = attribute(b"name").unwrap_or_default();
                        found.description = attribute(b"descr").unwrap_or_default();
                    },
                    (b"blip", Some(found)) => {
                        found.relationship = attribute(b"embed")?;
                        return fallback;
                    },
                    (b"AlternateContent", None) if matches!(event, Event::Start(_)) => {
                        wrappers.push(false);
                    },
                    (b"Fallback", None)
                        if matches!(event, Event::Start(_)) && wrappers.last() == Some(&true) =>
                    {
                        fallback = Some(Preview {
                            relationship: String::new(),
                            name: String::new(),
                            description: String::new(),
                        });
                    },
                    (b"chart", None) => {
                        if let Some(found) = wrappers.last_mut() {
                            *found |= attribute(b"id").is_some_and(|id| id == chart);
                        }
                    },
                    _ => {},
                }
            },
            Event::End(tag) => match tag.local_name().as_ref() {
                b"Fallback" if fallback.is_some() => return None,
                b"AlternateContent" => {
                    wrappers.pop();
                    if wrappers.is_empty() {
                        return None;
                    }
                },
                _ => {},
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}

fn next<'a>(reader: &mut Reader<&'a [u8]>) -> Option<Event<'a>> {
    loop {
        match reader.read_event().ok()? {
            Event::Comment(_) => continue,
            event => return Some(event),
        }
    }
}

fn single_frame(block: &[u8], drawing: Range<usize>, first: usize) -> bool {
    let mut branches = Reader::from_reader(block);
    branches.config_mut().trim_text(true);
    let Some(Event::Start(choice)) = next(&mut branches) else {
        return false;
    };
    let Some(Event::Start(frame)) = next(&mut branches) else {
        return false;
    };
    if choice.local_name().as_ref() != b"Choice"
        || first + branches.buffer_position() as usize != drawing.start + frame.len() + 2
        || branches.read_to_end(frame.name()).is_err()
        || first + branches.buffer_position() as usize != drawing.end
        || !matches!(next(&mut branches), Some(Event::End(_)))
    {
        return false;
    }
    match next(&mut branches) {
        Some(Event::Eof) => return true,
        Some(Event::Start(t)) if t.local_name().as_ref() == b"Fallback" => {
            let Some(Event::Start(picture)) = next(&mut branches) else {
                return false;
            };
            let Ok(content) = branches.read_to_end(picture.name()) else {
                return false;
            };
            let bytes = &block[content.start as usize..content.end as usize];
            if !(picture.local_name().as_ref() == b"pic"
                || (picture.local_name().as_ref() == b"drawing" && word_picture(bytes)))
                || !matches!(next(&mut branches), Some(Event::End(_)))
            {
                return false;
            }
        },
        Some(Event::Empty(t)) if t.local_name().as_ref() == b"Fallback" => {},
        _ => return false,
    }
    matches!(next(&mut branches), Some(Event::Eof))
}

fn word_picture(xml: &[u8]) -> bool {
    let mut reader = Reader::from_reader(xml);
    let mut picture = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag)) => match tag.local_name().as_ref() {
                b"pic" if !picture => picture = true,
                b"pic" | b"txbxContent" | b"chart" | b"drawing" | b"AlternateContent" => {
                    return false;
                },
                _ => {},
            },
            Ok(Event::Eof) => return picture,
            Err(_) => return false,
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_expand_a_whole_frame_in_a_real_compatibility_wrapper() {
        for (uri, extra, accepted) in [
            (litchi_ooxml_common::mce::NAMESPACE, "", true),
            (litchi_ooxml_common::mce::NAMESPACE, "<sp/>", false),
            ("urn:other", "", false),
        ] {
            let xml = format!(
                "\u{feff}<root xmlns:m=\"{uri}\"><m:AlternateContent><m:Choice Requires=\"cx\"> <!--drawing--> <frame></frame>{extra}</m:Choice><m:Fallback><pic></pic></m:Fallback></m:AlternateContent></root>"
            );
            let start = xml.find("<frame>").unwrap();
            let span = removal(xml.as_bytes(), start..start + "<frame></frame>".len());
            assert_eq!(span.is_some(), accepted);
            if let Some(block) = span {
                assert!(xml[block].starts_with("<m:AlternateContent>"));
            }
        }
    }

    #[test]
    fn a_text_box_wrapper_does_not_own_the_chart_inside() {
        let frame = r#"<frame><chart id="r1"/></frame>"#;
        let inner = format!(
            r#"<m:AlternateContent><m:Choice Requires="cx">{frame}</m:Choice><m:Fallback><pic><docPr name="P" descr="a&amp;b"/><blip embed="r2"/></pic></m:Fallback></m:AlternateContent>"#
        );
        for (content, wrapped) in [(frame.to_owned(), false), (inner.clone(), true)] {
            let xml = format!(
                r#"<root xmlns:m="{}"><m:AlternateContent><m:Choice Requires="wps"><box><txbxContent>{content}</txbxContent></box></m:Choice><m:Fallback><pict/></m:Fallback></m:AlternateContent></root>"#,
                litchi_ooxml_common::mce::NAMESPACE
            );
            let start = xml.find("<frame>").unwrap();
            let block = removal(xml.as_bytes(), start..start + frame.len()).unwrap();
            assert_eq!(&xml[block], if wrapped { inner.as_str() } else { frame });
            let found = preview(xml.as_bytes(), "r1");
            assert_eq!(found.is_some(), wrapped);
            if let Some(found) = found {
                assert_eq!(found.relationship, "r2");
                assert_eq!(
                    (found.name.as_str(), found.description.as_str()),
                    ("P", "a&b")
                );
            }
            assert!(preview(xml.as_bytes(), "r3").is_none());
        }
    }
}

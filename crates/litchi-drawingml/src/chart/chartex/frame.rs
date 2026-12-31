//! Office chart frames and their compatibility pictures.

use litchi_ooxml_common::mce::Capabilities;
use quick_xml::{NsReader, Reader, events::Event, name::ResolveResult};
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
    while origin.offset(reader.buffer_position())? < drawing.start {
        let start = origin.offset(reader.buffer_position())?;
        match reader.read_event().ok()? {
            Event::Start(tag) if tag.local_name().as_ref() == b"AlternateContent" => {
                let mc = matches!(reader.resolver().resolve_element(tag.name()).0,
                    ResolveResult::Bound(ns) if ns.as_ref() == litchi_ooxml_common::mce::NAMESPACE.as_bytes());
                let content = reader.read_to_end(tag.name()).ok()?;
                let end = origin.offset(reader.buffer_position())?;
                if drawing.start < end {
                    let first = origin.offset(content.start)?;
                    let block = xml.get(first..origin.offset(content.end)?)?;
                    return (mc && single_frame(block, drawing, first)).then_some(start..end);
                }
            },
            Event::Eof => return None,
            _ => {},
        }
    }
    Some(drawing)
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
}

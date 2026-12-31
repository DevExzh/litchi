//! Office chart frames and their compatibility pictures.

use litchi_ooxml_common::mce::Capabilities;
use quick_xml::{Reader, events::Event};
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
    let origin = litchi_core::xml::ReaderOrigin::of(xml).skipped();
    let mut reader = Reader::from_reader(xml);
    let position = |reader: &Reader<&[u8]>| origin + reader.buffer_position() as usize;
    while position(&reader) < drawing.start {
        let start = position(&reader);
        match reader.read_event().ok()? {
            Event::Start(tag) if tag.local_name().as_ref() == b"AlternateContent" => {
                let content = reader.read_to_end(tag.name()).ok()?;
                let end = position(&reader);
                if drawing.start < end {
                    let block =
                        xml.get(origin + content.start as usize..origin + content.end as usize)?;
                    return single_frame(block, xml.get(drawing)?).then_some(start..end);
                }
            },
            Event::Eof => return None,
            _ => {},
        }
    }
    Some(drawing)
}

fn single_frame(block: &[u8], drawing: &[u8]) -> bool {
    let mut branches = Reader::from_reader(block);
    branches.config_mut().trim_text(true);
    let Ok(Event::Start(choice)) = branches.read_event() else {
        return false;
    };
    let Ok(body) = branches.read_to_end(choice.name()) else {
        return false;
    };
    let selected = &block[body.start as usize..body.end as usize];
    if choice.local_name().as_ref() != b"Choice" || !std::ptr::eq(selected.trim_ascii(), drawing) {
        return false;
    }
    match branches.read_event() {
        Ok(Event::Eof) => return true,
        Ok(Event::Start(t)) if t.local_name().as_ref() == b"Fallback" => {
            let Ok(Event::Start(picture)) = branches.read_event() else {
                return false;
            };
            let Ok(content) = branches.read_to_end(picture.name()) else {
                return false;
            };
            let bytes = &block[content.start as usize..content.end as usize];
            if !(picture.local_name().as_ref() == b"pic"
                || (picture.local_name().as_ref() == b"drawing" && word_picture(bytes)))
                || !matches!(branches.read_event(), Ok(Event::End(_)))
            {
                return false;
            }
        },
        Ok(Event::Empty(t)) if t.local_name().as_ref() == b"Fallback" => {},
        _ => return false,
    }
    matches!(branches.read_event(), Ok(Event::Eof))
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

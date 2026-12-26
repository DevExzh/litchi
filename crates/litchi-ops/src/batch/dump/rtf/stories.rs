//! Headers and footers: each replays as the element without a paragraph, then
//! its paragraphs, runs and fields.

use super::super::{Doc, ElementKind, Error, File, Out, Props, body};
use crate::{BatchItem, Code, Key, Result, format::rtf::Rtf, transaction::SemanticLimits};

pub(in crate::batch::dump) fn append(out: &mut Out, file: &Rtf, doc: &Doc) -> Result<()> {
    let sections = file.package().sections();
    let mut exact = sections
        .iter()
        .skip(1)
        .all(|s| s.headers_footers.is_empty());
    let mut counts = [0usize; 2];
    let mut types = Vec::new();
    let stories = sections.first().map(|s| s.headers_footers.as_slice());
    for (index, story) in stories.unwrap_or_default().iter().enumerate() {
        let native = story.header_type;
        let first = out.items.len();
        let warnings = out.warnings.len();
        let kind = usize::from(!crate::format::rtf::is_header(native));
        let element = [ElementKind::Header, ElementKind::Footer][kind];
        let path = format!("/{}[{}]", element.as_str(), counts[kind] + 1);
        let copied = match file.read_story(0, index) {
            Some(story) if !types.contains(&native) && story.package().tables().is_empty() => {
                let file = File::Rtf(story.clone());
                body(out, &file.get("/body")?, &path, doc, false)?;
                super::objects::append(out, story.package(), &path);
                true
            },
            _ => false,
        };
        let items = out.items.len();
        if !copied || items >= SemanticLimits::default().max_operations() {
            out.items.truncate(first);
            out.warnings.truncate(warnings);
            exact = false;
            continue;
        }
        types.push(native);
        counts[kind] += 1;
        let kind = crate::format::rtf::story_type(native);
        let mut item = BatchItem::new("add");
        item.parent = Some("/".into());
        item.kind = Some(element.as_str().into());
        item.props = Some(Props::new().with(Key::wire("type"), kind));
        out.items.insert(first, item);
    }
    if !exact {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped RTF headers and footers of the sections after the first, with tables or beyond its limits",
        ));
    }
    Ok(())
}

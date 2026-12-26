//! Headers and footers: each replays as the element with its first
//! paragraph, then its other paragraphs, runs and fields.

use super::super::{Doc, ElementKind, Error, File, Out, Props, body};
use crate::{Code, Key, Result, format::rtf::Rtf, transaction::SemanticLimits};
use litchi_rtf::edit::StoryId;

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
        let copied = match file.story(StoryId::HeaderFooter(0, index)) {
            Some(story) if !types.contains(&native) && story.package().tables().is_empty() => {
                copy(out, story, &path, doc)?
            },
            _ => false,
        };
        let items = out.items.len();
        if !copied || items > SemanticLimits::default().max_operations() {
            out.items.truncate(first);
            out.warnings.truncate(warnings);
            exact = false;
            continue;
        }
        types.push(native);
        counts[kind] += 1;
        // The new header or footer has the first paragraph.
        let layout = out.items.get_mut(first).and_then(|item| {
            item.parent = Some("/".into());
            item.kind = Some(element.as_str().into());
            let kind = crate::format::rtf::story_type(native);
            item.props
                .replace(Props::new().with(Key::wire("type"), kind))
        });
        if let Some(layout) = layout.filter(|layout| !layout.is_empty()) {
            out.set(&format!("{path}/p[1]"), layout);
            if let Some(item) = out.items.pop() {
                out.items.insert(first + 1, item);
            }
        }
    }
    if !exact {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped RTF headers and footers of the sections after the first, with tables or beyond its limits",
        ));
    }
    Ok(())
}

/// Write the paragraphs of a story below `path`.
fn copy(out: &mut Out, story: &Rtf, path: &str, doc: &Doc) -> Result<bool> {
    let first = out.items.len();
    let file = File::Rtf(story.clone());
    body(out, &file.get("/body")?, path, doc, false)?;
    super::objects::append(out, story.package(), path);
    let item = out.items.get(first);
    Ok(item.is_some_and(|item| item.kind.as_deref() == Some("paragraph")))
}

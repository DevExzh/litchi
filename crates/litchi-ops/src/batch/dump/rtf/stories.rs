//! Headers and footers: each replays as the element without a paragraph, then
//! its paragraphs, runs and fields.

use super::super::{Doc, ElementKind, Error, File, Out, Props, body};
use crate::format::rtf::{Rtf, is_header, slot, story_type};
use crate::{BatchItem, Code, Key, Result, transaction::SemanticLimits};
use litchi_rtf::HeaderFooterType as T;

pub(in crate::batch::dump) fn append(out: &mut Out, file: &Rtf, doc: &Doc) -> Result<()> {
    let sections = file.package().sections();
    let mut exact = sections
        .iter()
        .skip(1)
        .all(|s| s.headers_footers.is_empty());
    let Some(section) = sections.first() else {
        return Ok(());
    };
    let stories = section.headers_footers.as_slice();
    let max = SemanticLimits::default().max_operations();
    let title = section.properties.title_page;
    let facing = file.package().raw().print_layout_settings().facing_pages;
    let mut counts = [0usize; 2];
    // A switch without a header or footer of its own keeps the pages empty.
    // The replay sets a switch only for a header or footer.
    let own = stories.iter().map(|story| story.header_type);
    let default = own
        .clone()
        .find(|kind| matches!(slot(*kind), T::Header | T::Footer));
    for (on, kinds) in [
        (title, [T::HeaderFirst, T::FooterFirst]),
        (facing, [T::HeaderLeft, T::FooterLeft]),
    ] {
        let Some(default) = default.filter(|_| on && !own.clone().any(|k| kinds.contains(&k)))
        else {
            continue;
        };
        if out.items.len() >= max {
            omitted(out);
            return Ok(());
        }
        let kind = usize::from(!is_header(default));
        counts[kind] += 1;
        out.items.push(empty(kinds[kind]));
    }
    let mut hidden = false;
    for (index, story) in stories.iter().enumerate() {
        let native = story.header_type;
        let shown = match native {
            T::HeaderFirst | T::FooterFirst => title,
            T::HeaderLeft | T::FooterLeft => facing,
            _ => true,
        };
        // The last header or footer of a place is the one that is shown.
        let mut later = own.clone().skip(index + 1);
        if !shown || later.any(|kind| slot(kind) == slot(native)) {
            hidden = true;
            continue;
        }
        let first = out.items.len();
        let warnings = out.warnings.len();
        let kind = usize::from(!is_header(native));
        let path = format!("/{}[{}]", ELEMENTS[kind].as_str(), counts[kind] + 1);
        let copied = match file.read_story(0, index) {
            Some(story) if story.package().tables().is_empty() => {
                let file = File::Rtf(story.clone());
                body(out, &file.get("/body")?, &path, doc, false)?;
                super::objects::append(out, story.package(), &path);
                out.items.len() < max
            },
            _ => false,
        };
        if !copied {
            out.items.truncate(first);
            out.warnings.truncate(warnings);
            exact = false;
            // Without it, the first or the even pages would show another one.
            if slot(native) != native || matches!(native, T::Header | T::Footer) || first >= max {
                continue;
            }
        }
        counts[kind] += 1;
        out.items.insert(first, empty(native));
    }
    if hidden {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped RTF headers and footers that the document does not show, because a later one takes their place or different first or even pages are off",
        ));
    }
    if !exact {
        omitted(out);
    }
    Ok(())
}

const ELEMENTS: [ElementKind; 2] = [ElementKind::Header, ElementKind::Footer];

/// Add a header or footer without a paragraph.
fn empty(native: T) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/".into());
    item.kind = Some(ELEMENTS[usize::from(!is_header(native))].as_str().into());
    item.props = Some(Props::new().with(Key::wire("type"), story_type(native)));
    item
}

fn omitted(out: &mut Out) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        "dump skipped RTF headers and footers of the sections after the first, with tables or beyond its limits",
    ));
}

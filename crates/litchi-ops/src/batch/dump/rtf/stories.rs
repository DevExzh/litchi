//! Headers and footers: each replays as the element without a paragraph, then
//! its paragraphs, runs and fields.

use super::super::{Doc, ElementKind, Error, File, Out, Props, body};
use crate::format::rtf::{Rtf, SECTION_PROPS, is_header, section_value, slot, story_type};
use crate::{BatchItem, Code, Key, Result, transaction::SemanticLimits};
use litchi_rtf::HeaderFooterType as T;

pub(in crate::batch::dump) fn append(out: &mut Out, file: &Rtf, doc: &Doc) -> Result<()> {
    let sections = file.package().sections();
    let mut exact = true;
    let start = out.items.len();
    let mut retained = definitions(out, file, &mut exact);
    if retained > 0 && retained != sections.len() {
        // A prefix would apply its last section's settings to every
        // remaining paragraph. Retain only the original first story.
        out.items.truncate(start);
        retained = 0;
    }

    let mut counts = [0usize; 2];
    let mut hidden = false;
    for (section, part) in sections.iter().take(retained.max(1)).enumerate() {
        let parent = if retained == 0 {
            "/".to_owned()
        } else {
            format!("/section[{}]", section + 1)
        };
        let stories = part.headers_footers.as_slice();
        let max = SemanticLimits::default().max_operations();
        let title = part.properties.title_page;
        let facing = file.package().raw().print_layout_settings().facing_pages;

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
            out.items.push(empty(kinds[kind], &parent));
        }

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
            let copied = match file.read_story(section, index) {
                Some(story) if story.package().tables().is_empty() => {
                    let file = File::Rtf(story.clone());
                    body(out, &file.get("/body")?, &path, doc, false)?;
                    super::objects::append(out, &story, &path);
                    out.items.len() < max
                        && (!story.near_replay_limit()
                            || super::fits_events(&story, out.items.len() - first))
                },
                _ => false,
            };
            if !copied {
                out.items.truncate(first);
                out.warnings.truncate(warnings);
                exact = false;
                // Without it, the first or the even pages would show another one.
                if slot(native) != native || matches!(native, T::Header | T::Footer) || first >= max
                {
                    continue;
                }
            }
            counts[kind] += 1;
            out.items.insert(first, empty(native, &parent));
        }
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
fn empty(native: T, parent: &str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.to_owned().into());
    item.kind = Some(ELEMENTS[usize::from(!is_header(native))].as_str().into());
    item.props = Some(Props::new().with(Key::wire("type"), story_type(native)));
    item
}

fn omitted(out: &mut Out) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        "dump omitted RTF section settings or stories outside supported paragraph boundaries, formatting or replay limits",
    ));
}

/// The dump has already recreated the paragraphs. Restore the section
/// boundaries before assigning headers by their section ordinals.
fn definitions(out: &mut Out, file: &Rtf, exact: &mut bool) -> usize {
    let package = file.package();
    let sections = package.sections();
    if sections.is_empty() {
        return 0;
    }
    let mut boundaries = package
        .raw()
        .body_story_events()
        .iter()
        .enumerate()
        .filter_map(|(order, event)| match event {
            litchi_rtf::BodyStoryEvent::SectionBreak(b) if b.next_section.is_some() => {
                Some((order, b))
            },
            _ => None,
        });
    let mut paragraphs = package.body().paragraphs().peekable();
    // Section insertion addresses paragraph ends, before any tables
    // at that same position. A table and a break can share a text offset.
    let mut tables = (0..package.tables().len())
        .filter_map(|i| package.table_replay_position(i).map(|(n, _)| (n, i)))
        .peekable();
    let mut position = 0;
    let max = SemanticLimits::default().max_operations();
    let defaults = litchi_rtf::SectionProperties::default();
    for (n, section) in sections.iter().enumerate() {
        if out.items.len() >= max {
            *exact = false;
            return n;
        }
        if n != 0 {
            let Some((order, boundary)) =
                boundaries.next().filter(|(_, b)| b.next_section == Some(n))
            else {
                *exact = false;
                return n;
            };
            let before = position;
            while paragraphs
                .next_if(|p| p.text_range().start < boundary.position)
                .is_some()
            {
                position += 1;
            }
            let start = paragraphs
                .peek()
                .map_or(package.text().len(), |p| p.text_range().start);
            while tables.next_if(|&(n, _)| n < position).is_some() {}
            if before == position
                || boundary.position != start
                || tables.peek().is_some_and(|&(at, i)| {
                    at == position
                        && package
                            .table_body_order(i)
                            .is_none_or(|(before, _)| before <= order)
                })
            {
                *exact = false;
                return n;
            }
        }
        let page = &section.properties;
        *exact &= page.columns.explicit.is_empty() && page.section_style.is_none();
        let mut props = Props::new();
        for (i, spec) in SECTION_PROPS.iter().enumerate() {
            let Some(v) = section_value(&section.properties, i) else {
                // Negative extents have no public length representation.
                *exact &= section_value(&defaults, i).is_none();
                continue;
            };
            let value = v.to_string();
            if section_value(&defaults, i).is_some_and(|d| d.to_string() == value) {
                continue;
            }
            // Use the same defaults and validation as insertion, without
            // treating the source section as an already applied setting.
            if !spec.access.add
                || crate::format::rtf::write::section_values(
                    &Props::new().with(Key::wire(spec.name), value.as_str()),
                    package,
                    sections.len(),
                )
                .is_err()
            {
                *exact = false;
                continue;
            }
            props.push(Key::wire(spec.name), value);
        }
        if sections.len() == 1 && props.is_empty() {
            return 0;
        }
        let mut item = BatchItem::new("add");
        item.parent = Some("/".into());
        item.kind = Some(ElementKind::Section.as_str().into());
        item.index = Some(position as i32);
        item.props = Some(props);
        out.items.push(item);
    }
    sections.len()
}

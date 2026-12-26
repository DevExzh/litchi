//! Headers and footers: each replays as the element without a paragraph, then
//! its paragraphs, runs and fields.

use super::super::{Doc, ElementKind, Error, File, Out, Props, body};
use crate::{
    BatchItem, Code, Key, Result,
    format::rtf::{Rtf, SECTION_PROPS, section_value},
    transaction::SemanticLimits,
};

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
    for (section, part) in sections.iter().take(retained.max(1)).enumerate() {
        let mut types = Vec::new();
        for (index, story) in part.headers_footers.iter().enumerate() {
            let native = story.header_type;
            let first = out.items.len();
            let warnings = out.warnings.len();
            let kind = usize::from(!crate::format::rtf::is_header(native));
            let element = [ElementKind::Header, ElementKind::Footer][kind];
            let path = format!("/{}[{}]", element.as_str(), counts[kind] + 1);
            let copied = match file.read_story(section, index) {
                Some(story) if !types.contains(&native) && story.package().tables().is_empty() => {
                    let file = File::Rtf(story.clone());
                    body(out, &file.get("/body")?, &path, doc, false)?;
                    super::objects::append(out, &story, &path);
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
            item.parent = Some(if retained == 0 {
                "/".into()
            } else {
                format!("/section[{}]", section + 1).into()
            });
            item.kind = Some(element.as_str().into());
            item.props = Some(Props::new().with(Key::wire("type"), kind));
            out.items.insert(first, item);
        }
    }
    if !exact {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump omitted RTF section settings or stories outside supported paragraph boundaries, formatting or replay limits",
        ));
    }
    Ok(())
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
        .section_breaks()
        .filter(|b| b.next_section.is_some());
    let mut paragraphs = package.body().paragraphs().peekable();
    let mut position = 0;
    let max = SemanticLimits::default().max_operations();
    let defaults = litchi_rtf::SectionProperties::default();
    for (n, section) in sections.iter().enumerate() {
        if out.items.len() >= max {
            *exact = false;
            return n;
        }
        if n != 0 {
            let Some(boundary) = boundaries.next().filter(|b| b.next_section == Some(n)) else {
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
            if before == position || boundary.position != start {
                *exact = false;
                return n;
            }
        }
        let page = &section.properties;
        *exact &= page.columns.explicit.is_empty() && page.section_style.is_none();
        let mut props = Props::new();
        for (i, spec) in SECTION_PROPS.iter().enumerate() {
            let Some(v) = section_value(&section.properties, i) else {
                continue;
            };
            let value = v.to_string();
            if section_value(&defaults, i).is_some_and(|d| d.to_string() == value) {
                continue;
            }
            if !spec.access.add
                || (i == 15
                    && !matches!(
                        value.as_str(),
                        "decimal" | "upperRoman" | "lowerRoman" | "upperLetter" | "lowerLetter"
                    ))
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
        item.index = Some(position);
        item.props = Some(props);
        out.items.push(item);
    }
    sections.len()
}

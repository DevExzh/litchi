//! Emit named definitions before the body that refers to them.
use super::super::{Command, ElementKind, Node, Out, children};
use crate::format::rtf::{Rtf, write::styles::valid_name};
use crate::{Code, Error, Key, Result};
use std::collections::HashSet;

pub(in crate::batch::dump) fn styles(
    out: &mut Out,
    sheet: &Node<'_>,
    file: &Rtf,
    names: &mut Vec<String>,
) -> Result<()> {
    let package = file.package();
    let mut seen = HashSet::new();
    let mut omitted = false;
    // Each add retains the growing stylesheet. Leave the original body
    // sequence intact when the definitions alone could fill the history.
    if file.near_replay_limit() || package.styles().len() > 256 {
        omitted = true;
    } else {
        for (node, style) in children(sheet).zip(package.styles()) {
            let name = style.name.as_ref();
            // Adding a note already creates its standard pair of styles.
            if !package.notes().is_empty()
                && matches!(
                    name,
                    "Footnote Text" | "Footnote Reference" | "Endnote Text" | "Endnote Reference"
                )
            {
                continue;
            }
            if !(style.is_paragraph_style() || style.is_character_style())
                || !valid_name(name)
                || !seen.insert(name.to_ascii_lowercase())
            {
                omitted = true;
                continue;
            }
            let mut props = out.props(
                &node?,
                ElementKind::Style,
                Command::Add,
                &[
                    "id",
                    "basedOn",
                    "next",
                    "hangingIndent",
                    "numId",
                    "numLevel",
                ],
            )?;
            let shading = props.get(Key::wire("shd")).is_some();
            let latin = props.get(Key::wire("font.latin")).is_some()
                || props.get(Key::wire("font.ascii")).is_some();
            props.retain(&mut |key, _| {
                !key.ends_with("Theme") && !(latin && key == "font") && !(shading && key == "fill")
            });
            names.push(name.to_owned());
            out.add("/styles", ElementKind::Style, props);
            omitted |= style.based_on.is_some()
                || style.linked_style.is_some()
                || style.next_style.is_some();
        }
    }
    if omitted {
        out.omitted_paragraph_properties = true;
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted RTF style relationships or definitions outside replay limits",
            )
            .with_property_wire("style"),
        );
    }
    Ok(())
}

// Ordinary lists are already replayed by the first numbered paragraph.
// Recreate the tables when independent instances, unused definitions or
// custom labels would otherwise be lost.
pub(in crate::batch::dump) fn lists(out: &mut Out, file: &Rtf) {
    use crate::{Props, format::rtf::number_format, transaction::SemanticLimits};
    use litchi_rtf::ListLevelType as F;
    let package = file.package();
    let defs = package.lists();
    let nums = package.list_overrides();
    if defs.is_empty() && nums.is_empty() {
        return;
    }
    let simple = !out.rtf_tables.custom_numbering
        && nums.len() == out.rtf_tables.lists.len()
        && nums.len() == defs.len()
        && nums.iter().all(|n| n.levels.is_empty())
        && defs.iter().all(|d| {
            d.levels.len() == 9
                && d.levels.iter().all(|l| {
                    let indent = (1 + i32::from(l.level)) * 720;
                    l.left_indent == Some(indent)
                        && l.start_at == 1
                        && l.level_type == d.levels[0].level_type
                        && match l.level_type {
                            F::Bullet => l.number_text == "•",
                            F::Decimal => l.number_text.as_bytes() == [l.level, b'.'],
                            _ => false,
                        }
                })
        });
    if simple {
        return;
    }
    let before = out.items.len();
    let room = SemanticLimits::default()
        .max_operations()
        .saturating_sub(before);
    let mut exact = true;
    let keep = (|| {
        if file.near_replay_limit() || defs.len() * 10 + nums.len() > room.min(256) {
            return None;
        }
        let mut ids = HashSet::new();
        for (i, d) in defs.iter().enumerate() {
            if matches!(d.id, 0 | -1) || !ids.insert(d.id) {
                return None;
            }
            let first = d.levels.first()?;
            exact &= d.levels.len() == 9 && d.name.is_empty() && d.style_name.is_empty();
            for l in &d.levels {
                let text = l.number_text.as_ref();
                let indent = l.left_indent.unwrap_or((i32::from(l.level) + 1) * 720);
                if !(0..=31680).contains(&indent)
                    || !(0..=32767).contains(&l.start_at)
                    || matches!(l.level_type, F::Other(_))
                    || text.is_empty()
                    || text.chars().count() > 255
                    || (l.is_bullet()
                        && (text.chars().count() != 1 || text.chars().any(char::is_control)))
                    || text.chars().any(|c| {
                        c == ';'
                            || c == '%'
                            || c.len_utf16() != 1
                            || (c.is_control() && c as u32 > u32::from(l.level))
                    })
                {
                    return None;
                }
                exact &= l.picture_index.is_none()
                    && l.formatting.is_none()
                    && !l.no_restart
                    && !l.include_previous
                    && l.follow == litchi_rtf::ListFollow::Tab;
                let initial = l.level == 0;
                if !initial
                    && l.level_type == first.level_type
                    && l.start_at == 1
                    && indent == 720 * (1 + i32::from(l.level))
                    && (l.is_bullet() && text == "•"
                        || !l.is_bullet() && text.as_bytes() == [l.level, b'.'])
                {
                    continue;
                }
                let mut props = Props::new();
                props.push(
                    Key::wire(if initial { "format" } else { "numFmt" }),
                    number_format(l.level_type),
                );
                props.push(
                    Key::wire(if initial { "text" } else { "lvlText" }),
                    text.to_owned(),
                );
                props.push(Key::wire("start"), l.start_at.to_string());
                props.push(Key::wire("indent"), indent.to_string());
                if initial {
                    props.push(Key::wire("id"), d.id.to_string());
                    out.add("/numbering", ElementKind::AbstractNum, props);
                } else {
                    out.set(
                        &format!("/numbering/abstractNum[{}]/level[{}]", i + 1, l.level + 1),
                        props,
                    );
                }
            }
        }
        for n in nums {
            if n.levels.len() > 1 || n.index <= 0 || !ids.contains(&n.list_id) {
                return None;
            }
            let mut props = Props::from_wire([
                ("id", n.index.to_string()),
                ("abstractNumId", n.list_id.to_string()),
            ]);
            if let Some(start) = n.levels.first().and_then(|v| v.start_at) {
                if !(0..=32767).contains(&start) {
                    return None;
                }
                props.push(Key::wire("start"), start.to_string());
            }
            exact &= n.levels.len() <= 1 && !n.levels.iter().any(|l| l.format_override);
            out.add("/numbering", ElementKind::Num, props);
        }
        Some(())
    })();
    if keep.is_none() {
        out.items.truncate(before);
        exact = false;
    } else {
        let count = out.items.len() - before;
        out.items[1..].rotate_right(count);
    }
    if !exact {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted unsupported RTF list definitions or levels",
            )
            .with_property_wire("numId"),
        );
    }
}

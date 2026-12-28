//! Rebuild style definitions before any body assignments. A second pass
//! resolves forward references and pairs linked styles only once.

use super::{Command, ElementKind, Node, Out, Props, Result, children, doc, style_id};
use crate::Key;
use litchi_doc::{StyleDefinition, StyleKind};
use std::collections::HashSet;

// The two styles of a new document, by name.
const TEMPLATE: [&str; 2] = ["Normal", "Default Paragraph Font"];

pub(super) fn emit(
    out: &mut Out,
    root: &crate::format::doc::Node<'_>,
    known: &mut Vec<String>,
) -> Result<()> {
    let Some(sheet) = root.style_sheet()? else {
        return Ok(());
    };
    let mut references = Vec::new();
    let mut template_priority = false;
    let mut preceding = out.items.len();
    let mut adds_alias = false;
    // The first style and key that the replay will not have.
    let mut skipped = None;
    let mut skip = |style, key| {
        skipped.get_or_insert((style, key));
    };
    // Names and ids the replay has taken, without regard to case. A new
    // style keeps its id as an alternate name, so both must stay unique.
    let mut names = HashSet::new();
    for name in ["normal", "defaultparagraphfont", "default paragraph font"] {
        take(&mut names, name.to_owned());
    }
    let styles = Node::Doc(root.styles_node());
    // The two template slots precede all user-defined styles, which can
    // then take the old name of a renamed one.
    for node in children(&styles) {
        let node = node?;
        let Some(index) = node
            .as_doc()
            .and_then(|n| n.own_position())
            .map(|p| p.get())
        else {
            continue;
        };
        let Some(s) = sheet.styles()[index].as_ref() else {
            continue;
        };
        if !matches!(s.kind, StyleKind::Paragraph | StyleKind::Character) {
            skip(s.name.as_str(), "type");
            continue;
        }
        let default = match index {
            0 => Some(("Normal", TEMPLATE[0])),
            10 => Some(("DefaultParagraphFont", TEMPLATE[1])),
            _ => None,
        };
        if default.is_some_and(|(_, name)| s.name == name)
            && s.character_properties().is_some_and(<[u8]>::is_empty)
            && s.paragraph_sprms().is_none_or(<[u8]>::is_empty)
            && s.base_style.is_none()
            && s.next_style == s.index
            && !s.flags.quick_format
            && !s.flags.semi_hidden
            && !s.flags.unhide_when_used
            && !s.flags.locked
            && s.post_2000
                .as_ref()
                .is_none_or(|p| p.linked_style.is_none() && p.priority == 0)
        {
            template_priority |= s.post_2000.is_some();
            continue;
        }
        let id = style_id(&node)?;
        if id.is_empty()
            || id.encode_utf16().count() > 253
            || s.name.trim().is_empty()
            || s.name.encode_utf16().count() > 253
        {
            skip(s.name.as_str(), "name");
            continue;
        }
        if let Some((original, name)) = default {
            known.retain(|v| v != original);
            names.remove(&original.to_lowercase());
            names.remove(&name.to_lowercase());
        }
        let name = s.name.to_lowercase();
        let duplicate = names.contains(&name);
        let lower = id.to_lowercase();
        if (duplicate || lower != name) && names.contains(&lower) && default.is_none() {
            skip(s.name.as_str(), "id");
            continue;
        }
        if !duplicate {
            take(&mut names, name);
        }
        take(&mut names, lower);
        let mut props = out.props(
            &node,
            ElementKind::Style,
            if default.is_some() {
                Command::Set
            } else {
                Command::Add
            },
            &["basedOn", "next", "linked", "direction"],
        )?;
        let separate = props.get(Key::wire("font.hAnsi")) != props.get(Key::wire("font"));
        // The reader accepts duplicate display names and disambiguates
        // their ids by slot. Use the unique id as the replay name.
        let unnamed = duplicate
            || default.map_or_else(
                || s.name.encode_utf16().count() + 1 + id.encode_utf16().count() > 253,
                |(_, name)| s.name == name,
            );
        if unnamed && default.is_none_or(|(_, name)| s.name != name) {
            skip(s.name.as_str(), "name");
        }
        props.retain(&mut |key, value| {
            if key.starts_with("font") && value.as_text().is_some_and(|v| v.trim().is_empty()) {
                skip(s.name.as_str(), "font");
                return false;
            }
            match key {
                "font.latin" => false,
                "name" => !unnamed,
                "font" => !separate,
                "font.ascii" | "font.hAnsi" => separate,
                _ => true,
            }
        });
        doc::one_effect(out, &node, &mut props, &|pair| {
            ([sheet.last_effect(None, Some(s.index), pair), None], false)
        });
        if let Some((original, _)) = default {
            out.set(&format!("/styles/{original}"), props);
        } else {
            if !unnamed && !adds_alias && sheet.header().stdf_size == 18 {
                adds_alias = !s
                    .name
                    .chars()
                    .filter(|c| c.is_alphanumeric())
                    .eq(id.chars());
            }
            out.add("/styles", ElementKind::Style, props);
        }
        if s.aliases.iter().any(|alias| *alias != id) {
            skip(s.name.as_str(), "aliases");
        }
        if s.revision.is_some() {
            skip(s.name.as_str(), "revision");
        }
        if let Some(key) = lost(s).filter(|_| default.is_none()) {
            skip(s.name.as_str(), key);
        }
        if let (Some((original, _)), true) = (default, duplicate) {
            // The slot keeps the name of the template.
            known.push(original.to_owned());
            references.push((s, original.to_owned()));
        } else {
            known.push(id.clone());
            references.push((s, id));
        }
    }
    // Adding an id as an alias extends every short prefix with zero.
    // Avoid introducing new assignments on a second dump of that replay.
    if adds_alias {
        out.items.retain_mut(|item| {
            if preceding > 0 {
                preceding -= 1;
                return true;
            }
            if let Some(props) = &mut item.props {
                props.retain(&mut |key, value| {
                    key != "uiPriority" || !matches!(value, crate::PropValue::Int(0))
                });
                // A template can have just a reference, emitted below.
                return !props.is_empty();
            }
            true
        });
    }
    // Any priority extends all template slots with zero. Preserve the
    // extended prefix even when neither template has other assignments.
    if template_priority && references.is_empty() {
        let mut props = Props::new();
        props.push(Key::wire("uiPriority"), 0_i64);
        out.set("/styles/Normal", props);
    }
    for (s, id) in references {
        let mut props = Props::new();
        let linked = s.post_2000.as_ref().and_then(|p| p.linked_style);
        for (key, index) in [
            ("basedOn", s.base_style),
            (
                "next",
                (s.kind == StyleKind::Paragraph && s.next_style != s.index).then_some(s.next_style),
            ),
            ("linked", linked.filter(|&i| i > s.index && s.index != 0)),
        ] {
            if let Some(i) = index {
                if let Some(other) = sheet.get(i)
                    && (other.kind == s.kind) != (key == "linked")
                    && let Some(name) = root.style_name(i)
                    && known.iter().any(|k| k == name)
                {
                    props.push(Key::wire(key), name.to_owned());
                } else {
                    skip(s.name.as_str(), key);
                }
            }
        }
        out.set(&format!("/styles/{id}"), props);
    }
    if let Some((style, key)) = skipped {
        let message = format!("dump skipped parts of DOC styles, the first `{key}` of `{style}`");
        doc::warn_key(out, message, key);
    }
    Ok(())
}

#[inline(never)]
fn take(names: &mut HashSet<String>, name: String) {
    names.insert(name);
}

// The first setting no assignment writes, mostly of the style list in Word.
fn lost(s: &StyleDefinition) -> Option<&'static str> {
    let f = &s.flags;
    Some(match () {
        () if s.invariant_id != 0xffe => "customStyle",
        () if f.hidden => "hidden",
        () if f.auto_redefine => "autoRedefine",
        () => return None,
    })
}

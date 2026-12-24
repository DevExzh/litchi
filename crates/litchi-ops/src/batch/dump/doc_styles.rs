//! Rebuild style definitions before any body assignments. A second pass
//! resolves forward references and pairs linked styles only once.

use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, doc,
    style_id,
};
use crate::Key;
use litchi_doc::{StyleDefinition, StyleKind};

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
    // The first style and key that the replay will not have.
    let mut skipped: Option<(String, &'static str)> = None;
    let mut skip = |style: &str, key| {
        skipped.get_or_insert_with(|| (style.to_owned(), key));
    };
    // Names and ids the replay has taken, without regard to case. A new
    // style keeps its id as an alternate name, so both must stay unique.
    let mut names = std::collections::HashSet::from(
        ["Normal", "DefaultParagraphFont", "Default Paragraph Font"].map(str::to_lowercase),
    );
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
            skip(&s.name, "type");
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
            && s.post_2000
                .as_ref()
                .is_none_or(|p| p.linked_style.is_none())
        {
            continue;
        }
        let id = style_id(&node)?;
        if id.is_empty()
            || id.encode_utf16().count() > 253
            || s.name.trim().is_empty()
            || s.name.encode_utf16().count() > 253
        {
            skip(&s.name, "name");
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
            skip(&s.name, "id");
            continue;
        }
        if !duplicate {
            names.insert(name);
        }
        names.insert(lower);
        let mut props = out.props(
            &node,
            ElementKind::Style,
            if default.is_some() {
                Command::Set
            } else {
                Command::Add
            },
            &["basedOn", "next", "linked"],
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
            skip(&s.name, "name");
        }
        props = props
            .into_iter()
            .filter(|(key, value)| {
                if key.as_str().starts_with("font")
                    && value.as_text().is_some_and(|v| v.trim().is_empty())
                {
                    skip(&s.name, "font");
                    return false;
                }
                match key.as_str() {
                    "font.latin" => false,
                    "name" => !unnamed,
                    "font" => !separate,
                    "font.ascii" | "font.hAnsi" => separate,
                    _ => true,
                }
            })
            .collect();
        doc::one_effect(out, &node, &mut props, &|pair| {
            ([sheet.last_effect(None, Some(s.index), pair), None], false)
        });
        if let Some((original, _)) = default {
            out.set(&format!("/styles/{original}"), props);
        } else {
            out.add("/styles", ElementKind::Style, props);
        }
        for (lost, key) in [
            (s.invariant_id != 0xffe && default.is_none(), "customStyle"),
            (s.aliases.iter().any(|alias| *alias != id), "aliases"),
            (s.revision.is_some(), "revision"),
        ]
        .into_iter()
        .chain(flags(s).filter(|_| default.is_none()))
        {
            if lost {
                skip(&s.name, key);
            }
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
                    skip(&s.name, key);
                }
            }
        }
        out.set(&format!("/styles/{id}"), props);
    }
    if let Some((style, key)) = skipped {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped parts of DOC styles, the first `{key}` of `{style}`"),
            )
            .with_property_wire(key)
            .with_format(FileFormat::Doc),
        );
    }
    Ok(())
}

// The settings of the style list in Word, which no assignment writes.
fn flags(s: &StyleDefinition) -> impl Iterator<Item = (bool, &'static str)> {
    let f = &s.flags;
    [
        (
            s.post_2000.as_ref().is_some_and(|p| p.priority != 0),
            "uiPriority",
        ),
        (f.quick_format, "qFormat"),
        (f.semi_hidden, "semiHidden"),
        (f.unhide_when_used, "unhideWhenUsed"),
        (f.locked, "locked"),
        (f.hidden, "hidden"),
        (f.auto_redefine, "autoRedefine"),
    ]
    .into_iter()
}

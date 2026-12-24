//! Rebuild style definitions before any body assignments. A second pass
//! resolves forward references and pairs linked styles only once.

use super::{Command, ElementKind, Node, Out, Props, Result, children, doc, style_id};
use crate::Key;
use litchi_doc::StyleKind;

pub(super) fn emit(
    out: &mut Out,
    root: &crate::format::doc::Node<'_>,
    known: &mut Vec<String>,
) -> Result<()> {
    let Some(sheet) = root.style_sheet()? else {
        return Ok(());
    };
    // All definitions precede the body, so their snapshots contain the
    // template and an increasing number of accumulated STSH records.
    let mut image = 0usize;
    let mut history = 0usize;
    let mut bytes = 65536usize;
    for s in sheet.styles().iter().flatten() {
        image = image.saturating_add(s.raw_std.len() + 64);
        bytes = bytes.saturating_add(image);
        history = history.saturating_add(bytes.saturating_mul(4));
    }
    if history > crate::transaction::SemanticLimits::default().max_snapshot_bytes() / 2 {
        doc::warn(
            out,
            "dump skipped DOC styles to keep replay within the snapshot budget",
        );
        return Ok(());
    }
    let mut references = Vec::new();
    let mut skipped = false;
    let mut names = std::collections::HashSet::new();
    for node in children(&Node::Doc(root.styles_node())) {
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
            skipped = true;
            continue;
        }
        let duplicate = !names.insert(s.name.to_ascii_lowercase());
        let default = match index {
            0 => Some("Normal"),
            10 => Some("DefaultParagraphFont"),
            _ => None,
        };
        if default.is_some()
            && s.name
                == if index == 0 {
                    "Normal"
                } else {
                    "Default Paragraph Font"
                }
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
            || (default.is_none() && known.iter().any(|k| k.eq_ignore_ascii_case(&id)))
        {
            skipped = true;
            continue;
        }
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
        if let Some(original) = default {
            if s.name
                == if index == 0 {
                    "Normal"
                } else {
                    "Default Paragraph Font"
                }
            {
                props = props.into_iter().filter(|(key, _)| key != "name").collect();
            }
            out.set(&format!("/styles/{original}"), props);
        } else {
            // The reader accepts duplicate display names and disambiguates
            // their ids by slot. Use the unique id as the replay name.
            if duplicate || s.name.encode_utf16().count() + 1 + id.encode_utf16().count() > 253 {
                props = props.into_iter().filter(|(key, _)| key != "name").collect();
                skipped = true;
            }
            out.add("/styles", ElementKind::Style, props);
        }
        if !known.contains(&id) {
            known.push(id.clone());
        }
        references.push((s, id));
        skipped |= s.revision.is_some() || s.invariant_id != 0xffe && default.is_none();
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
                    skipped = true;
                }
            }
        }
        out.set(&format!("/styles/{id}"), props);
    }
    if skipped {
        doc::warn(
            out,
            "dump skipped DOC style records or attributes without a writable equivalent",
        );
    }
    Ok(())
}

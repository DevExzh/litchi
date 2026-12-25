//! The formatting that all text of a header, footer or note shares.
use super::super::{
    props::{align, script_value},
    spec,
};
use super::{Code, Kind, LeafKind, LeafNode, Node, Props, Result, Staged, paragraph, refusal};
use crate::node::Value;
use litchi_odt::body::TextPropertyUpdate;

/// A formatting key of a story's text.
#[derive(Clone, Copy)]
pub(in crate::format::odt) enum Key {
    Align,
    Direction,
    /// A position in the shared character value order.
    Character(usize),
}

/// The value of `key` when the text of all `nodes` agrees on it.
#[inline(never)]
pub(in crate::format::odt) fn common(
    nodes: &mut dyn Iterator<Item = LeafNode<'_>>,
    key: Key,
) -> Option<Value<'static>> {
    compare(nodes, key).ok().flatten()
}

/// The node around `node` that supplies its inherited formatting. The
/// paragraph that refers to a note does not format the text of the note.
fn outer<'a>(node: &LeafNode<'a>) -> Option<LeafNode<'a>> {
    node.parent()
        .filter(|p| !matches!(p.kind(), LeafKind::Footnote | LeafKind::Endnote))
}

/// The shared value of `key`, or an error when parts of the text differ.
fn compare(
    nodes: &mut dyn Iterator<Item = LeafNode<'_>>,
    key: Key,
) -> std::result::Result<Option<Value<'static>>, ()> {
    let mut common: Option<Option<Value<'static>>> = None;
    for node in nodes {
        let block = matches!(node.kind(), LeafKind::Paragraph | LeafKind::Heading);
        if let Key::Character(_) = key {
            // An enclosing paragraph supplies defaults to nested spans.
            // Count its own value only where it also has unwrapped text.
            if node.children().next().is_some()
                && node
                    .children()
                    .all(|n| matches!(n.kind(), LeafKind::Span | LeafKind::Hyperlink))
            {
                continue;
            }
        } else if !block {
            continue;
        }
        let v = std::iter::successors(Some(node), outer).find_map(|n| {
            let style = n.formatting_style(&n.style_name()?)?;
            let (p, t) = style.resolved_properties();
            match key {
                Key::Align => align(p.align()),
                Key::Direction => style
                    .right_to_left()
                    .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
                Key::Character(slot) => script_value(t, slot),
            }
        });
        if common.as_ref().is_some_and(|old| *old != v) {
            return Err(());
        }
        common = Some(v);
    }
    Ok(common.flatten())
}

/// Whether a node's style holds two spellings of a property that `change`
/// assigns, so that an equal value still has to be written.
pub(super) fn conflicts(
    mut nodes: &mut dyn Iterator<Item = LeafNode<'_>>,
    change: &TextPropertyUpdate,
) -> bool {
    Iterator::any(&mut nodes, |n| {
        n.style_name()
            .and_then(|name| n.formatting_style(&name))
            .is_some_and(|s| s.resolved_properties().1.has_conflicting_attributes(change))
    })
}

/// The key at `index` of the note properties.
const fn note_key(index: usize) -> Option<Key> {
    Some(match index {
        3 => Key::Character(6),
        4 => Key::Character(4),
        5 => Key::Character(0),
        6 => Key::Character(1),
        7 => Key::Character(5),
        8 => Key::Character(2),
        9 => Key::Direction,
        10 => Key::Align,
        11 => Key::Character(14),
        12 => Key::Character(13),
        13 => Key::Character(12),
        14..=16 => Key::Character(index + 1),
        _ => return None,
    })
}

pub(in crate::format::odt) fn note_value(
    note: LeafNode<'_>,
    index: usize,
) -> Option<Value<'static>> {
    common(&mut note.text_nodes(), note_key(index)?)
}

/// Whether parts of the text differ in `key`.
pub(super) fn differs(nodes: &mut dyn Iterator<Item = LeafNode<'_>>, key: Key) -> bool {
    compare(nodes, key).is_err()
}

/// Whether the text has effects or languages beyond the font, size, weight,
/// posture, color and underline.
pub(super) fn has_effects(mut nodes: &mut dyn Iterator<Item = LeafNode<'_>>) -> bool {
    Iterator::any(&mut nodes, |node| {
        node.style_name()
            .and_then(|name| node.formatting_style(&name))
            .is_some_and(|style| {
                let text = style.resolved_properties().1;
                // The styles of links often turn proofing off, as language `zxx`.
                (3..=3)
                    .chain(7..=11)
                    .chain(18..=27)
                    .chain(29..=30)
                    .any(|slot| match script_value(text, slot) {
                        None | Some(Value::Bool(false) | Value::Token("none")) => false,
                        Some(Value::Text(language)) => !language.starts_with("zxx"),
                        Some(_) => true,
                    })
            })
    })
}

/// Whether a new note with one paragraph, the shared formatting and the next
/// number would differ from `note`.
pub(crate) fn note_loses(note: LeafNode<'_>) -> bool {
    let mut blocks = 0;
    let nodes = note.text_nodes().any(|node| {
        let span = node.kind() == LeafKind::Span;
        blocks += usize::from(!span);
        blocks > 1
            || node
                .children()
                .any(|child| !matches!(child.kind(), LeafKind::Text | LeafKind::Span))
            || !span && node.common_style_name().is_some()
    });
    nodes
        || has_effects(&mut note.text_nodes())
        || blocks != note.children().count()
        || (0..spec::NOTE_PROPS.len())
            .filter_map(note_key)
            .any(|key| differs(&mut note.text_nodes(), key))
}

/// Whether `key` holds a Word value that OpenDocument text here cannot store.
pub(super) fn word_only(key: &str, value: &crate::props::PropValue<'_>) -> bool {
    let names = match key {
        "align" => "distribute mediumKashida highKashida lowKashida thaiDistribute numTab",
        "underline" => {
            "double dotted dash wave thick words dottedHeavy dashedHeavy dashLong dashLongHeavy \
             dotDash dashDotHeavy dotDotDash dashDotDotHeavy wavyHeavy wavyDouble"
        },
        _ => return false,
    };
    value
        .as_text()
        .is_some_and(|value| paragraph::matches_any(value, names))
}

#[cold]
pub(super) fn unsupported(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "an ODT note or hyperlink cannot store this value",
    )
    .with_property_wire(name)
}

/// Drop the formatting of a note set that repeats the values it reads.
pub(super) fn settle_note(node: &Node<'_>, props: &Props<'_>, staged: &mut Staged) -> Result<()> {
    let Some(note) = node.leaf() else {
        return Ok(());
    };
    for (key, value) in props {
        let Some((index, spec)) = spec::NOTE_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| s.name.eq_ignore_ascii_case(key.as_str()))
        else {
            continue;
        };
        if index == 0 {
            continue;
        }
        match note_value(note, index) {
            Some(held) if paragraph::equal(value, spec.ty, &held)? => {},
            _ => return Ok(()),
        }
    }
    if !conflicts(&mut note.text_nodes(), &staged.text_properties) {
        staged.text_properties = Default::default();
        staged.paragraph_properties = Default::default();
    }
    Ok(())
}

/// Whether a note kind takes the property at `index` through its text.
pub(super) const fn is_note(kind: Kind) -> bool {
    matches!(kind, Kind::Footnote | Kind::Endnote)
}

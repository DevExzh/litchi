//! The formatting that all text of a header, footer or note shares.
use super::super::{
    props::{align, paragraph_value, script_value},
    spec,
};
use super::{Code, Kind, LeafKind, LeafNode, Node, Props, Result, Staged, paragraph, refusal};
use crate::node::Value;
use litchi_odt::body::{Style, TextPropertyUpdate};

/// A formatting key of a story's text.
#[derive(Clone, Copy)]
pub(in crate::format::odt) enum Key {
    Align,
    Direction,
    /// A position in the shared character value order.
    Character(usize),
}

/// A style that formats a node of a story. The parts of a node follow each
/// other from the node outwards; a node without a style has one empty part.
#[derive(Clone, Copy)]
struct Part<'a> {
    style: Option<Style<'a>>,
    /// The node names this style itself.
    own: bool,
    /// The last part of its node.
    last: bool,
    /// The node is a paragraph or heading.
    block: bool,
    /// The node has text outside of nested spans.
    text: bool,
}

/// The styles that format a header, footer, note or hyperlink, looked up once
/// for all keys. Empty when no style is involved, so that every key is unset.
pub(crate) struct Shared<'a>(Vec<Part<'a>>);

impl<'a> Shared<'a> {
    #[inline(never)]
    pub(in crate::format::odt) fn of(nodes: &mut dyn Iterator<Item = LeafNode<'a>>) -> Self {
        let is_block = |kind| matches!(kind, LeafKind::Paragraph | LeafKind::Heading);
        let is_inline = |kind| matches!(kind, LeafKind::Span | LeafKind::Hyperlink);
        let mut parts = Vec::new();
        // Nodes without a style agree on every key: one part stands for all.
        let mut plain = Part {
            style: None,
            own: false,
            last: true,
            block: false,
            text: false,
        };
        for node in nodes {
            // An enclosing paragraph supplies defaults to nested spans. Count
            // its own value only where it also has unwrapped text.
            let mut children = node.children().peekable();
            let text = children.peek().is_none() || children.any(|child| !is_inline(child.kind()));
            let block = is_block(node.kind());
            let first = parts.len();
            let mut next = Some(node);
            while let Some(current) = next {
                if let Some(name) = current.style_name()
                    && let Some(style) = current.formatting_style(&name)
                {
                    parts.push(Part {
                        style: Some(style),
                        own: current.id() == node.id(),
                        last: false,
                        block,
                        text,
                    });
                }
                next = current.parent().filter(|parent| {
                    is_inline(current.kind())
                        && (is_inline(parent.kind()) || is_block(parent.kind()))
                });
            }
            if parts.len() == first {
                plain.block |= block;
                plain.text |= text;
            } else if let Some(part) = parts.last_mut() {
                part.last = true;
            }
        }
        if !parts.is_empty() && (plain.block || plain.text) {
            parts.push(plain);
        }
        Self(parts)
    }

    pub(in crate::format::odt) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    /// The value of `key`, or an error when parts of the text differ.
    fn compare(&self, key: Key) -> std::result::Result<Option<Value<'static>>, ()> {
        let mut common: Option<Option<Value<'static>>> = None;
        for node in self.0.chunk_by(|part, _| !part.last) {
            let counts = match key {
                Key::Character(_) => node[0].text,
                _ => node[0].block,
            };
            if !counts {
                continue;
            }
            let value = node.iter().filter_map(|part| part.style).find_map(|style| {
                let (paragraph, text) = style.resolved_properties();
                match key {
                    Key::Align => align(paragraph.align()),
                    Key::Direction => style
                        .right_to_left()
                        .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
                    Key::Character(slot) => script_value(text, slot),
                }
            });
            if common.as_ref().is_some_and(|old| *old != value) {
                return Err(());
            }
            common = Some(value);
        }
        Ok(common.flatten())
    }

    /// The value of `key` when all the text agrees on it.
    pub(in crate::format::odt) fn value(&self, key: Key) -> Option<Value<'static>> {
        self.compare(key).ok().flatten()
    }

    /// Whether the text differs in one of `keys`, or has formatting beyond
    /// the font, size, weight, posture, color, underline, alignment and
    /// direction.
    pub(super) fn loses(&self, mut keys: &mut dyn Iterator<Item = Key>) -> bool {
        self.0.iter().filter(|part| part.own).any(|part| {
            let Some(style) = part.style else {
                return false;
            };
            let (paragraph, text) = style.resolved_properties();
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
                || part.block
                    && (3..=11).chain(24..=41).any(|index| {
                        match paragraph_value(paragraph, index) {
                            None | Some(Value::Bool(false)) => false,
                            Some(Value::Text(value)) => !matches!(&*value, "100%" | "none"),
                            Some(Value::Length(length)) => length.emu() != 0,
                            Some(_) => true,
                        }
                    })
        }) || Iterator::any(&mut keys, |key| self.compare(key).is_err())
    }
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
    shared: &Shared<'_>,
    index: usize,
) -> Option<Value<'static>> {
    match shared.value(note_key(index)?)? {
        Value::Bool(underline) if index == 8 => Some(underline_token(underline)),
        value => Some(value),
    }
}

/// An underline as notes and hyperlinks spell it.
pub(super) const fn underline_token(on: bool) -> Value<'static> {
    Value::Token(if on { "single" } else { "none" })
}

/// Whether a new note with one paragraph, the shared formatting and the next
/// number would differ from `note`.
pub(crate) fn note_loses(note: LeafNode<'_>) -> bool {
    let mut blocks = note
        .text_nodes()
        .filter(|node| node.kind() != LeafKind::Span);
    let named = blocks
        .next()
        .is_some_and(|block| block.common_style_name().is_some());
    named
        || blocks.next().is_some()
        || !note.has_plain_markup()
        || Shared::of(&mut note.text_nodes())
            .loses(&mut (0..spec::NOTE_PROPS.len()).filter_map(note_key))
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
    if staged.reads_paragraph && note.text_nodes().next().is_none() {
        let mut names = props.iter().map(|(key, _)| key.as_str());
        let name = names.find(|name| !name.eq_ignore_ascii_case("text"));
        return Err(unsupported(name.unwrap_or("text")));
    }
    let shared = Shared::of(&mut note.text_nodes());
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
        match note_value(&shared, index) {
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

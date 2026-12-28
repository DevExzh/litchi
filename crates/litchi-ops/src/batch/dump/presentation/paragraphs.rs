//! Paragraph properties that apply to a whole box, or to one paragraph.
use super::{Omissions, Props};
use crate::Key;
use crate::format::pptx::{TextLoss, paragraph_props};
use litchi_drawingml::text::body::{Bullet, Paragraph, ParagraphProperties};

/// The properties of a box that its paragraphs can also have on their own.
const OWN: [&str; 6] = [
    "align",
    "list",
    "indent",
    "marginLeft",
    "marginRight",
    "lineSpacing",
];

/// The properties for one paragraph, by its number.
pub(super) type Own = Vec<(usize, Props<'static>)>;

/// Take what the paragraphs do not share out of the properties of their box,
/// and return what each of them needs in addition to the box.
pub(super) fn split(
    paragraphs: &[Paragraph],
    props: &mut Props<'static>,
    loss: &mut TextLoss,
) -> Own {
    let mut own: Vec<_> = paragraphs
        .iter()
        .map(|p| paragraph_props(p, loss))
        .collect();
    for name in OWN {
        let key = Key::wire(name);
        let mut values = own.iter().map(|props| props.get(key.clone()));
        let first = values.next().flatten();
        let shared = first.is_some() && values.all(|value| value == first);
        if shared && props.get(key).is_some() {
            for props in &mut own {
                props.retain(&mut |key, _| key != name);
            }
        } else {
            props.retain(&mut |key, _| key != name);
        }
    }
    let own = own.into_iter().enumerate();
    own.map(|(index, props)| (index + 1, props))
        .filter(|(_, props)| !props.is_empty())
        .collect()
}

/// Whether a paragraph has properties that neither its box nor its `own`
/// carry. The properties of a box are those of the first paragraph.
pub(super) fn lost(paragraphs: &[Paragraph], shape: &Props<'_>, own: &Own) -> bool {
    let Some(first) = paragraphs.first() else {
        return false;
    };
    let first = &first.properties;
    let language = |p: &ParagraphProperties| {
        let run = p.default_run.as_ref();
        run.is_some_and(|run| run.language.is_some())
    };
    let mut own = own.iter().peekable();
    paragraphs.iter().enumerate().any(|(index, paragraph)| {
        let own = own.next_if(|(number, _)| *number == index + 1);
        let p = &paragraph.properties;
        let has = |props: &Props<'_>, name| props.get(Key::wire(name)).is_some();
        let owns = |name| own.is_some_and(|(_, props)| has(props, name));
        // The value of the paragraph, and whether the box can carry it.
        let values = [
            ("level", p.level.is_some(), false),
            ("lang", language(p), false),
            ("list", p.bullet.is_some(), p.bullet == first.bullet),
            (
                "align",
                p.alignment.is_some(),
                p.alignment == first.alignment,
            ),
            ("indent", p.indent.is_some(), p.indent == first.indent),
            (
                "marginLeft",
                p.margin_left.is_some(),
                p.margin_left == first.margin_left,
            ),
            (
                "marginRight",
                p.margin_right.is_some(),
                p.margin_right == first.margin_right,
            ),
            (
                "lineSpacing",
                p.line_spacing.is_some(),
                p.line_spacing == first.line_spacing,
            ),
            (
                "spaceBefore",
                p.space_before.is_some(),
                p.space_before == first.space_before,
            ),
            (
                "spaceAfter",
                p.space_after.is_some(),
                p.space_after == first.space_after,
            ),
            (
                "direction",
                p.right_to_left.is_some(),
                p.right_to_left == first.right_to_left,
            ),
        ];
        // The numbering scheme has no custom start.
        p.tab_stops.is_some()
            || matches!(
                p.bullet,
                Some(Bullet::AutoNumber {
                    start_at: Some(2..),
                    ..
                })
            )
            || values
                .into_iter()
                .enumerate()
                .any(|(at, (name, present, same))| {
                    let kept = if at > 1 && has(shape, name) {
                        same
                    } else {
                        !present
                    };
                    !kept && !owns(name)
                })
    })
}

/// Give the box what its paragraphs share, and return the rest. Boxes that
/// are not written in full have the properties of their first paragraph, as
/// have all boxes for the direction and the space around paragraphs.
pub(super) fn shape(
    loss: &mut Omissions,
    node: &super::Node<'_>,
    props: &mut Props<'static>,
    text: &str,
) -> Own {
    let paragraphs = node
        .as_pptx()
        .and_then(|node| node.cached_shape_paragraphs());
    let Some(paragraphs) = paragraphs else {
        return Own::new();
    };
    if paragraphs
        .iter()
        .all(|p| p.properties == Default::default())
    {
        return Own::new();
    }
    let own = if loss.extras && !text.is_empty() {
        split(paragraphs, props, &mut TextLoss::default())
    } else {
        Own::new()
    };
    if lost(paragraphs, props, &own) {
        let path = || (node.positional_path().to_string(), 0);
        loss.paragraphs.get_or_insert_with(path).1 += 1;
    }
    own
}

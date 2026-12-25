//! New hyperlinks and the formatting their text shares.
use super::{Attribute, Code, LeafNew, LeafNode, Result, Staged, refusal, story};
use crate::node::Value;
use litchi_odt::body::NewLink;

/// The key at `index` of the hyperlink properties.
const fn key(index: usize) -> Option<story::Key> {
    Some(story::Key::Character(match index {
        6 => 5,
        7 => 6,
        8 => 4,
        9 => 2,
        10 => 0,
        11 => 1,
        _ => return None,
    }))
}

fn nodes(link: LeafNode<'_>) -> impl Iterator<Item = LeafNode<'_>> {
    std::iter::once(link).chain(link.text_nodes())
}

/// The anchor, character style and formatting of a hyperlink.
pub(in crate::format::odt) fn value(link: LeafNode<'_>, index: usize) -> Option<Value<'_>> {
    match index {
        4 => {
            let href = link.attribute(Attribute::Href)?;
            href.strip_prefix('#')
                .map(|anchor| Value::Text(anchor.to_owned().into()))
        },
        5 => link.common_style_name().map(Value::Text),
        _ => match story::common(&mut nodes(link), key(index)?)? {
            Value::Bool(underline) if index == 9 => {
                Some(Value::Token(if underline { "single" } else { "none" }))
            },
            value => Some(value),
        },
    }
}

/// Whether the text of `link` has formatting its keys do not describe.
pub(crate) fn loses(link: LeafNode<'_>) -> bool {
    story::has_effects(&mut nodes(link))
        || (6..=11)
            .filter_map(key)
            .any(|key| story::differs(&mut nodes(link), key))
}

/// The new hyperlink with `text` and the staged properties. An anchor is a
/// target in this document.
pub(super) fn new(staged: Staged, text: String) -> Result<LeafNew> {
    let mut link = NewLink::default();
    let (mut url, mut anchor) = (None, None);
    for (attribute, value) in staged.attributes {
        match attribute {
            Attribute::Href => url = value,
            Attribute::AnchorType => anchor = value.filter(|anchor| !anchor.is_empty()),
            Attribute::Title => link.title = value,
            Attribute::TargetFrame => link.target_frame = value,
            _ => link.style = value,
        }
    }
    link.href = match (url, anchor) {
        (Some(url), None) => url,
        (None, Some(anchor)) => format!("#{anchor}"),
        (Some(url), Some(anchor)) if url.strip_prefix('#') == Some(&anchor) => url,
        (Some(_), Some(_)) => {
            return Err(refusal(
                Code::InvalidArgument,
                "an ODT hyperlink takes either `url` or `anchor`",
            )
            .with_property_wire("anchor"));
        },
        (None, None) => {
            return Err(super::missing(
                "url",
                "an ODT hyperlink needs a `url` or an `anchor`",
            ));
        },
    };
    link.text = text;
    link.properties = staged.text_properties;
    Ok(LeafNew::Link(Box::new(link)))
}

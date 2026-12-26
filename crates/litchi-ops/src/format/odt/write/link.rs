//! New hyperlinks and the formatting their text shares.
use super::{Attribute, Code, LeafNew, LeafNode, Props, Result, Staged, refusal, story};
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

/// The styles that format the text of a hyperlink.
pub(in crate::format::odt) fn shared(link: LeafNode<'_>) -> story::Shared<'_> {
    story::Shared::of(&mut nodes(link))
}

/// The anchor and character style of a hyperlink.
pub(in crate::format::odt) fn value(link: LeafNode<'_>, index: usize) -> Option<Value<'_>> {
    if index == 5 {
        return link.common_style_name().map(Value::Text);
    }
    link.link_anchor().map(Value::Text)
}

/// The formatting that all text of a hyperlink shares.
pub(in crate::format::odt) fn formatting(
    shared: &story::Shared<'_>,
    index: usize,
) -> Option<Value<'static>> {
    match shared.value(key(index)?)? {
        Value::Bool(underline) if index == 9 => Some(story::underline_token(underline)),
        value => Some(value),
    }
}

/// Whether a new hyperlink with the text of `link` and its keys would differ.
pub(crate) fn loses(link: LeafNode<'_>) -> bool {
    !link.has_plain_markup() || shared(link).loses(&mut (6..=11).filter_map(key))
}

/// The new hyperlink with `text` and the staged properties. An anchor is a
/// target in this document.
pub(super) fn new(staged: Staged, text: String, props: &Props<'_>) -> Result<LeafNew> {
    let mut link = Box::<NewLink>::default();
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
            // OfficeCLI takes both and keeps the URL.
            let mut names = props.iter().map(|(key, _)| key.as_str());
            let name = names.find(|name| name.eq_ignore_ascii_case("anchor"));
            return Err(refusal(
                Code::UnsupportedProperty,
                "an ODT hyperlink takes either `url` or `anchor`",
            )
            .with_property_wire(name.unwrap_or("anchor")));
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
    let look = &mut link.properties;
    if link.style.is_none()
        && look.underline.is_none()
        && look.color.is_none()
        && !link.text.is_empty()
    {
        // The look of a new DOCX link: Word gives a link in ODT none of its own.
        look.underline = Some(true);
        look.color = Some(litchi_core::style::RGBColor::new(0x05, 0x63, 0xc1));
    }
    Ok(LeafNew::Link(link))
}

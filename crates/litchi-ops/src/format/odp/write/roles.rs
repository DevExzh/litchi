//! Presentation attributes of existing slides and text frames.
use super::{Code, Error, Node, Odp, Result};
use litchi_odp::scene::ObjectKind;

pub(super) fn check(file: &Odp) -> Result<()> {
    let xml = file.content_xml()?;
    let scene = file.scene()?;
    if !file
        .0
        .presentation_names
        .get_or_init(|| scene.can_edit_roles(xml))
    {
        return Err(super::admission::style_refusal());
    }
    Ok(())
}

pub(crate) fn placeholder(role: &str) -> Option<&'static str> {
    static ROLES: &[&str] = &[
        "title",
        "outline",
        "subtitle",
        "text",
        "header",
        "footer",
        "date-time",
        "page-number",
    ];
    ROLES.iter().copied().find(|r| r.eq_ignore_ascii_case(role))
}

pub(super) fn role(file: &Odp, node: Option<&Node<'_>>, value: &str) -> Result<&'static str> {
    let role = if value.eq_ignore_ascii_case("body") {
        "outline"
    } else if let Some(role) = placeholder(value) {
        role
    } else {
        let code = if matches!(
            value.to_ascii_lowercase().as_str(),
            "chart" | "picture" | "graphic" | "table" | "object" | "media" | "notes"
        ) {
            Code::UnsupportedProperty
        } else {
            Code::InvalidValue
        };
        return Err(Error::new(
            code,
            "expected a text placeholder role such as title, subtitle or outline",
        ));
    };
    check(file)?;
    if node
        .and_then(Node::object)
        .is_none_or(|o| o.kind() != ObjectKind::Frame || o.story().is_none())
    {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "only a text frame accepts a placeholder role",
        ));
    }
    Ok(role)
}

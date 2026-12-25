//! Hyperlink elements.
use super::super::{Attribute, Body};
use super::{Ns, Result, close_element, push_attribute, require_bound, validate_attribute, xml};

pub(super) fn render_link(out: &mut String, body: Body<'_>, href: &str, text: &str) -> Result<()> {
    let prefixes = body.prefixes();
    let t = prefixes.prefix(Ns::Text);
    validate_attribute(body, Attribute::Href, Some(href))?;
    xml::check_text(text, "hyperlink text")?;
    require_bound(prefixes, Ns::Xlink)?;
    out.push('<');
    out.push_str(t);
    out.push_str(":a");
    push_attribute(out, prefixes, Ns::Xlink, "type", "simple");
    push_attribute(out, prefixes, Ns::Xlink, "href", href);
    close_element(out, prefixes, Ns::Text, "a", |out| {
        xml::encode_text(out, prefixes, text);
    });
    Ok(())
}

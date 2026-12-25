//! Hyperlink elements.
use super::super::{Attribute, Body, TextPropertyUpdate};
use super::{
    BodyEdits, Ns, Result, StyleFamily, check_text_style, close_element, push_attribute,
    require_bound, validate_attribute, xml,
};

/// A hyperlink with its optional attributes and formatting.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct NewLink {
    /// The target IRI, `#name` for a place in the document.
    pub href: String,
    /// The text.
    pub text: String,
    /// The tooltip (`office:title`).
    pub title: Option<String>,
    /// The target frame (`office:target-frame-name`).
    pub target_frame: Option<String>,
    /// An existing character style of the link.
    pub style: Option<String>,
    /// Formatting of the text layered over the style.
    pub properties: TextPropertyUpdate,
}

impl BodyEdits {
    pub(super) fn render_link(
        &mut self,
        out: &mut String,
        body: Body<'_>,
        link: &NewLink,
    ) -> Result<()> {
        let prefixes = body.prefixes();
        validate_attribute(body, Attribute::Href, Some(&link.href))?;
        validate_attribute(body, Attribute::Title, link.title.as_deref())?;
        validate_attribute(body, Attribute::TargetFrame, link.target_frame.as_deref())?;
        xml::check_text(&link.text, "hyperlink text")?;
        link.properties.validate()?;
        if let Some(style) = &link.style {
            check_text_style(body, style)?;
        }
        require_bound(prefixes, Ns::Xlink)?;
        prefixes.tag(out, "<", Ns::Text, "a", "");
        push_attribute(out, prefixes, Ns::Xlink, "type", "simple");
        push_attribute(out, prefixes, Ns::Xlink, "href", &link.href);
        for (ns, local, value) in [
            (Ns::Office, "title", &link.title),
            (Ns::Office, "target-frame-name", &link.target_frame),
            (Ns::Text, "style-name", &link.style),
        ] {
            if let Some(value) = value {
                push_attribute(out, prefixes, ns, local, value);
            }
        }
        // The style of the link itself has to be a common style, so direct
        // formatting goes on a span inside it.
        let span = if link.properties.is_empty() {
            None
        } else {
            Some(
                self.styles
                    .derive(body, StyleFamily::Text, None, Some(&link.properties), None)?,
            )
        };
        close_element(out, prefixes, Ns::Text, "a", &mut |out| {
            if let Some(name) = &span {
                prefixes.tag(out, "<", Ns::Text, "span", "");
                push_attribute(out, prefixes, Ns::Text, "style-name", name);
                close_element(out, prefixes, Ns::Text, "span", &mut |out| {
                    xml::encode_text(out, prefixes, &link.text);
                });
            } else {
                xml::encode_text(out, prefixes, &link.text);
            }
        });
        Ok(())
    }
}

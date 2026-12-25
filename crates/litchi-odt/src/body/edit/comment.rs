//! Annotation elements.
use super::super::xml::Prefixes;
use super::{Ns, Result, render_paragraph, require_bound, xml};

pub(super) fn render(
    out: &mut String,
    prefixes: &Prefixes,
    text: &str,
    author: Option<&str>,
) -> Result<()> {
    xml::check_text(text, "comment text")?;
    prefixes.tag(out, "<", Ns::Office, "annotation", ">");
    if let Some(author) = author {
        xml::check_text(author, "comment author")?;
        require_bound(prefixes, Ns::Dc)?;
        prefixes.tag(out, "<", Ns::Dc, "creator", ">");
        xml::escape_into(out, author);
        prefixes.tag(out, "</", Ns::Dc, "creator", ">");
    }
    render_paragraph(out, prefixes, None, text);
    prefixes.tag(out, "</", Ns::Office, "annotation", ">");
    Ok(())
}

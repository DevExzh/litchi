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
    let o = prefixes.prefix(Ns::Office);
    out.push('<');
    out.push_str(o);
    out.push_str(":annotation>");
    if let Some(author) = author {
        xml::check_text(author, "comment author")?;
        require_bound(prefixes, Ns::Dc)?;
        let dc = prefixes.prefix(Ns::Dc);
        out.push('<');
        out.push_str(dc);
        out.push_str(":creator>");
        xml::escape_into(out, author);
        out.push_str("</");
        out.push_str(dc);
        out.push_str(":creator>");
    }
    render_paragraph(out, prefixes, None, text);
    out.push_str("</");
    out.push_str(o);
    out.push_str(":annotation>");
    Ok(())
}

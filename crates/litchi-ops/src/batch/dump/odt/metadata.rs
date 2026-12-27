//! ODT document properties follow the body in a single edit. Putting them before
//! the body would charge their bytes to every replay snapshot.

use super::super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, PropValue, Result};
use crate::transaction::SemanticLimits;

#[inline(never)]
pub(super) fn warn(out: &mut Out, message: &'static str, property: Option<&'static str>) {
    let mut error = Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Odt);
    if let Some(name) = property {
        error = error.with_property_wire(name);
    }
    out.warnings.push(error);
}

pub(in crate::batch::dump) fn document_properties(
    out: &mut Out,
    root: &Node<'_>,
    blank: &crate::File,
) -> Result<()> {
    let Some(odt) = root.as_odt() else {
        return Ok(());
    };
    let xml = odt.metadata_xml()?.unwrap_or_default();
    let (page, skipped) = odt.page_dump()?;
    if skipped {
        warn(
            out,
            "dump skipped additional ODT page layouts, explicit column widths, header or footer geometry, or unsupported page values",
            Some("pageLayout"),
        );
    }
    let limits = SemanticLimits::default();
    if out.items.len() > limits.max_operations() {
        // Runs can follow all paragraph adds, so cutting the batch here
        // could leave thousands of empty paragraphs. Keep the visible text.
        let text = odt.dump_body_text()?;
        let comments = super::marks::discard_comments(out);
        out.items.truncate(1);
        let plain = crate::Props::new();
        out.add("/body", ElementKind::Paragraph, crate::Props::new());
        super::split_run(out, "/body/p[1]", &text, &plain, &plain, &mut 0, 0);
        warn(
            out,
            if comments {
                "dump kept ODT text without structure, formatting or comments at the batch operation limit"
            } else {
                "dump kept ODT body text without its structure or formatting at the batch operation limit"
            },
            None,
        );
    }
    let before = out.items.len();
    let mut omitted = odt.dump_regions(&mut |header, props| {
        out.add(
            "/",
            if header {
                ElementKind::Header
            } else {
                ElementKind::Footer
            },
            props,
        );
    })?;
    if out.items.len() > before
        && (out.items.len() > limits.max_operations()
            || !super::history::fits(out, blank, 0, limits.max_snapshot_bytes())?)
    {
        out.items.truncate(before);
        omitted = false;
        warn(
            out,
            "dump skipped the headers and footers to keep the batch within the replay limits",
            None,
        );
    }
    let (writable, other) = fields(&xml);
    let mut warning = other.then_some("dump skipped read-only or custom ODT metadata");
    if writable || page {
        // One value is limited to 1 MiB. Keep the entire source part
        // within that bound, including repeated keywords and XML syntax.
        if xml.len() > 1024 * 1024 {
            warning = Some("dump skipped ODT metadata above the 1 MiB replay limit");
        } else if out.items.len() >= limits.max_operations() {
            warning = Some("dump skipped ODT metadata to stay within the batch operation limit");
        } else if !super::history::fits(
            out,
            blank,
            xml.len() + if page { 1024 } else { 0 },
            limits.max_snapshot_bytes(),
        )? {
            warning = Some("dump skipped ODT metadata to stay within the replay history limit");
        } else {
            let mut props = out.props(root, ElementKind::Document, Command::Set, &[])?;
            if odt.dump_default_scripts(&mut props)? {
                warn(
                    out,
                    "dump skipped unsupported ODT defaults for script languages, relative sizes or font formatting",
                    Some("docDefaults"),
                );
            } else if props.is_empty() {
                warning = Some("dump skipped unreadable ODT document properties");
            }
            if matches!(props.get(crate::keys::KEYWORDS), Some(PropValue::List(words)) if words.iter().any(String::is_empty))
            {
                warning = Some("dump skipped ODT keywords containing an empty entry");
                props.retain(&mut |key, _| key != "keywords");
            }
            out.set("/", props);
        }
    }
    if let Some(message) = warning {
        warn(out, message, Some("metadata"));
    }
    if omitted {
        warn(
            out,
            "dump keeps the text of the first master page's headers and footers and the formatting that all of it shares, without named styles, lists, tables, links, pictures, fields inside the text and other content",
            None,
        );
    }
    Ok(())
}

/// Check opening tag names only. A template's xlink:title or meta:date
/// does not describe the document. Ignore the producer's namespace prefixes.
fn fields(xml: &[u8]) -> (bool, bool) {
    let mut writable = false;
    let mut other = false;
    for start in memchr::memchr_iter(b'<', xml) {
        let tag = &xml[start + 1..];
        if matches!(tag.first(), Some(b'/' | b'!' | b'?')) {
            continue;
        }
        let name = tag
            .split(|c| c.is_ascii_whitespace() || matches!(c, b'/' | b'>' | b'<'))
            .next()
            .unwrap_or_default();
        let local = name.rsplit(|&c| c == b':').next().unwrap_or_default();
        match local {
            b"title" | b"subject" | b"description" | b"creator" | b"initial-creator"
            | b"keyword" => writable = true,
            b"editing-cycles" | b"creation-date" | b"date" | b"language" | b"user-defined" => {
                other = true
            },
            _ => continue,
        }
        if writable && other {
            break;
        }
    }
    (writable, other)
}

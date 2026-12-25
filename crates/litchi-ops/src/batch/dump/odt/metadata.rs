//! ODT document properties are a single final edit. Putting them before
//! the body would charge their bytes to every replay snapshot.

use super::super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, PropValue, Result};
use crate::transaction::SemanticLimits;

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
        out.warnings.push(Error::new(Code::UnsupportedProperty, "dump skipped additional ODT page layouts, explicit column widths or unsupported page values").with_property_wire("pageLayout").with_format(FileFormat::Odt));
    }
    let (writable, other) = fields(&xml);
    let mut warning = other.then_some("dump skipped read-only or custom ODT metadata");
    if writable || page {
        let limits = SemanticLimits::default();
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
            if props.is_empty() {
                warning = Some("dump skipped unreadable ODT document properties");
            }
            if matches!(props.get(crate::keys::KEYWORDS), Some(PropValue::List(words)) if words.iter().any(String::is_empty))
            {
                warning = Some("dump skipped ODT keywords containing an empty entry");
                props = props
                    .into_iter()
                    .filter(|(key, _)| key.as_str() != "keywords")
                    .collect();
            }
            out.set("/", props);
        }
    }
    if let Some(message) = warning {
        out.warnings.push(
            Error::new(Code::UnsupportedProperty, message)
                .with_property_wire("metadata")
                .with_format(FileFormat::Odt),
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
    let limits = SemanticLimits::default();
    if out.items.len() > before
        && (out.items.len() > limits.max_operations()
            || !super::history::fits(out, blank, 0, limits.max_snapshot_bytes())?)
    {
        out.items.truncate(before);
        omitted = true;
    }
    if omitted {
        out.warnings.push(Error::new(Code::UnsupportedProperty,"dump skipped header or footer content that cannot be replayed on the first master page").with_format(FileFormat::Odt));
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

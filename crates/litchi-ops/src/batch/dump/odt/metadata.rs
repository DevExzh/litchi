//! ODT document properties are a single final edit. Putting them before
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
    let (page, optional, skipped) = odt.page_dump()?;
    if skipped {
        warn(
            out,
            "dump skipped additional ODT page layouts, explicit column widths, header or footer geometry, or unsupported page values",
            Some("pageLayout"),
        );
    }
    let (writable, other) = fields(&xml);
    let mut warning = other.then_some("dump skipped read-only or custom ODT metadata");
    let mut settings = crate::Props::new();
    let mut root_set = false;
    if writable || page || optional {
        let limits = SemanticLimits::default();
        // One value is limited to 1 MiB. Keep the entire source part
        // within that bound, including repeated keywords and XML syntax.
        if xml.len() > 1024 * 1024 {
            warning = Some("dump skipped ODT metadata above the 1 MiB replay limit");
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
            if optional {
                settings = crate::format::odt::Node::take_settings(&mut props);
            }
            if !props.is_empty() {
                if out.items.len() >= limits.max_operations() {
                    warning =
                        Some("dump skipped ODT metadata to stay within the batch operation limit");
                } else if !super::history::fits(
                    out,
                    blank,
                    xml.len() + if page { 1024 } else { 0 },
                    limits.max_snapshot_bytes(),
                )? {
                    warning =
                        Some("dump skipped ODT metadata to stay within the replay history limit");
                } else {
                    out.set("/", props);
                    root_set = true;
                }
            }
        }
    }
    if let Some(message) = warning {
        warn(out, message, Some("metadata"));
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
        omitted = false;
        warn(
            out,
            "dump skipped the headers and footers to keep the batch within the replay limits",
            None,
        );
    }
    if omitted {
        warn(
            out,
            "dump keeps the text of the first master page's headers and footers and the formatting that all of it shares, without named styles, lists, tables, links, pictures, fields inside the text and other content",
            None,
        );
    }
    // A settings-only edit must not consume a slot or snapshot needed by
    // an existing definition, header or footer. Reuse the root set if present.
    super::definitions(out, root, blank)?;
    if !settings.is_empty() {
        // Three bounded font names and the remaining scalar style attributes.
        if (!root_set && out.items.len() >= limits.max_operations())
            || !super::history::fits(out, blank, 2048, limits.max_snapshot_bytes())?
        {
            warn(
                out,
                "dump skipped ODT defaults or facing margins to keep the batch within the replay limits",
                Some("docDefaults"),
            );
        } else if root_set
            // The history check can reorder body inlines.
            && let Some(props) = out
                .items
                .iter_mut()
                .rev()
                .find(|item| item.path.as_deref() == Some("/") && item.command == "set")
                .and_then(|item| item.props.as_mut())
        {
            props.extend(settings);
        } else {
            out.set("/", settings);
        }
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

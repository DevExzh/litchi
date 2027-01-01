//! Publish document properties after the body, so earlier snapshots
//! do not retain their bytes.

pub(super) mod limits;
use super::super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, PropValue, Result};
use super::{BatchItem, Props};
use crate::transaction::SemanticLimits;

/// Whether a value has white space only, which the metadata part cannot hold.
fn blank_text(text: &str) -> bool {
    !text.is_empty()
        && text
            .bytes()
            .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
}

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
    if odt.has_revisions()? {
        warn(
            out,
            "dump omits ODT tracked changes, including deleted text, authors and dates",
            None,
        );
    }
    let xml = odt.metadata_xml()?.unwrap_or_default();
    let (page, optional, skipped) = odt.page_dump()?;
    if skipped {
        warn(
            out,
            "dump skipped additional ODT page layouts, explicit column widths, header or footer geometry, or unsupported page values",
            Some("pageLayout"),
        );
    }
    let (writable, other, language) = fields(&xml);
    let mut warning = other.then_some("dump skipped read-only or custom ODT metadata");
    let mut settings = Props::new();
    let mut root_set = false;
    if writable || page || optional {
        let limits = SemanticLimits::default();
        // One value is limited to 1 MiB. Keep the entire source part
        // within that bound, including repeated keywords and XML syntax.
        if xml.len() > 1024 * 1024 {
            warning = Some("dump skipped ODT metadata above the 1 MiB replay limit");
        } else {
            let mut project = |extra| {
                out.props_from(
                    root,
                    ElementKind::Document,
                    Command::Set,
                    &[],
                    Some(odt.document_dump_format(extra)?),
                )
            };
            let mut props = if writable || page {
                project(false)?
            } else {
                Props::new()
            };
            if optional {
                settings = project(true)?;
            }
            if odt.dump_default_scripts(&mut settings)? {
                warn(
                    out,
                    "dump skipped unsupported ODT defaults for script languages, relative sizes or font formatting",
                    Some("docDefaults"),
                );
            } else if props.is_empty() && settings.is_empty() {
                warning = Some("dump skipped unreadable ODT document properties");
            }
            if matches!(props.get(crate::keys::KEYWORDS), Some(PropValue::List(words)) if words.iter().any(String::is_empty))
            {
                warning = Some("dump skipped ODT keywords containing an empty entry");
                props.retain(&mut |key, _| key != "keywords");
            }
            // Only the edit that writes the value refuses it, and would then
            // take all properties of the document with it.
            let count = props.len();
            props.retain(&mut |_, value| match value {
                PropValue::List(words) => !words.iter().any(|word| blank_text(word)),
                value => !value.as_text().is_some_and(blank_text),
            });
            if props.len() < count {
                warning = Some("dump skipped ODT metadata that consists of white space");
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
    let mut sections = Vec::new();
    let mut omitted = odt.dump_regions(&mut sections, &mut |header, props| {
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
    for name in sections {
        out.warnings.push(Error::new(Code::UnsupportedElement, format!(
            "dump omits the boundary, columns, protection, hidden state and links of header or footer section {name:?}. Hidden text can become visible"
        )));
    }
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
        limits::append_settings(out, settings, root_set);
    }
    // Language is writable only through the metadata path. Keep the root
    // settings and all earlier commands if this last edit cannot fit.
    if language {
        let required = out.items.len();
        if xml.len() <= 1024 * 1024
            && let Ok(Some(value)) = odt.document_language()
        {
            out.set(
                "/metadata",
                Props::new().with(crate::Key::wire("language"), value),
            );
            limits::settle_tail(out, required);
        }
        if out.items.len() == required {
            warn(
                out,
                "dump could not restore the ODT document language",
                Some("language"),
            );
        }
    }
    Ok(())
}

/// Check opening tag names only. A template's xlink:title or meta:date
/// does not describe the document. Ignore the producer's namespace prefixes.
fn fields(xml: &[u8]) -> (bool, bool, bool) {
    let mut writable = false;
    let mut other = false;
    let mut language = false;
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
            b"language" => language = true,
            b"editing-cycles" | b"creation-date" | b"date" | b"user-defined" => other = true,
            _ => continue,
        }
        if writable && other && language {
            break;
        }
    }
    (writable, other, language)
}

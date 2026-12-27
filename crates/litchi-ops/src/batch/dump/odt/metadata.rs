//! Publish document properties after the body, so earlier snapshots
//! do not retain their bytes.

use super::super::trial;
use super::super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, PropValue, Result};
use super::{BatchItem, Props};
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
        append_settings(out, settings, root_set);
    }
    Ok(())
}

fn append_settings(out: &mut Out, settings: Props<'static>, root_set: bool) {
    let limits = SemanticLimits::default();
    let near = retained(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4;
    // Ordinary documents still use a single root command. During a trial
    // the original title, numbering and page geometry must remain required.
    if !near
        && root_set
        && let Some(props) = out
            .items
            .iter_mut()
            .rev()
            .find(|item| item.path.as_deref() == Some("/") && item.command == "set")
            .and_then(|item| item.props.as_mut())
    {
        props.extend(settings);
        return;
    }
    out.set("/", settings);
    let count = out.items.len();
    if !near && count <= limits.max_operations() {
        return;
    }
    let mut ranks = vec![0; count];
    ranks[count - 1] = 1;
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        near,
        &retained,
        &mut |_, _, _| {},
    );
    if out.items.len() < count {
        warn(
            out,
            "dump skipped ODT defaults or page settings to keep the batch within the replay limits",
            Some("docDefaults"),
        );
    }
}

/// Best effort retains the entire package at each edit, including every
/// earlier picture. Use payload lengths without decoding or scanning them.
/// This only selects dumps to try. The batch engine decides what fits.
fn retained(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut package = 4096usize;
    let mut total = 0usize;
    for item in items {
        if let Some(props) = &item.props {
            let (mut rows, mut cols) = (0usize, 0usize);
            for (key, value) in props {
                let bytes = match (key.as_str(), value) {
                    ("rows", PropValue::Int(n)) => {
                        rows = *n as usize;
                        0
                    },
                    ("cols", PropValue::Int(n)) => {
                        cols = *n as usize;
                        0
                    },
                    (_, PropValue::Text(s)) => s.len(),
                    (_, PropValue::List(list)) => list.iter().map(String::len).sum(),
                    _ => 0,
                };
                package = package.saturating_add(32).saturating_add(bytes);
            }
            // Table creation also writes the cells without later commands.
            package = package.saturating_add(rows.saturating_mul(cols).saturating_mul(80));
        }
        total = total.saturating_add(package);
    }
    total.saturating_add(package)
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

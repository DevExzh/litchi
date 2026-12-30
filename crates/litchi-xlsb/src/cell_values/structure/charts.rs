//! Chart data references whose source worksheet goes away.

use super::{Error, Result, excel_name_eq};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::{is_drawingml_chart_name, sheet_name::Rename};
use quick_xml::{events::Event, reader::NsReader};

fn unsupported() -> Error {
    super::children::unsupported(
        "a chart has a complex formula or cache. Redirect its data in Excel before removing the sheet",
    )
}

#[derive(Clone, Copy)]
enum Role {
    Text,
    Categories,
    Values,
    Other,
}

fn deleted(text: &str, removed: &[Rename<'_>]) -> bool {
    let Some((sheet, address)) = text.trim().rsplit_once('!') else {
        return false;
    };
    let bare = sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\''));
    let name = bare.map(|s| s.replace("''", "'"));
    removed
        .iter()
        .any(|r| excel_name_eq(name.as_deref().unwrap_or(sheet), r.before))
        && litchi_sheet::formula::text::parse_range(address).is_some()
}

// Excel discards category and X caches, shows the error in series names
// and supplies a single numeric point for values, Y values and bubble sizes.
fn cache(role: Role, prefix: &str) -> String {
    let (kind, format, value) = match role {
        Role::Text => ("strCache", String::new(), "#REF!"),
        Role::Values => (
            "numCache",
            format!("<{prefix}formatCode>General</{prefix}formatCode>"),
            "1",
        ),
        Role::Categories | Role::Other => return String::new(),
    };
    format!(
        r#"<{prefix}{kind}>{format}<{prefix}ptCount val="1"/><{prefix}pt idx="0"><{prefix}v>{value}</{prefix}v></{prefix}pt></{prefix}{kind}>"#
    )
}

/// Only discard the cache's own points. Producer extensions can contain
/// independent data, so leave the whole operation pending in that case.
fn skip_cache(reader: &mut NsReader<&[u8]>) -> Result<()> {
    let mut depth = 1usize;
    while depth != 0 {
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_error| unsupported())?;
        if matches!(event, Event::Start(_)) {
            depth += 1;
        }
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                if !is_drawingml_chart_name(&ns, e.name(), local.as_ref())
                    || !matches!(local.as_ref(), b"formatCode" | b"ptCount" | b"pt" | b"v")
                    || e.attributes().any(|a| {
                        !a.is_ok_and(|a| matches!(a.key.as_ref(), b"idx" | b"val" | b"formatCode"))
                    })
                {
                    return Err(unsupported());
                }
            },
            Event::End(_) => depth -= 1,
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {},
            Event::Eof | Event::Decl(_) | Event::PI(_) | Event::DocType(_) | Event::Comment(_) => {
                return Err(unsupported());
            },
        }
    }
    Ok(())
}

/// The shared XML dependency scan has already bounded depth and formula
/// text. Splice just the formula text and adjacent cache at their source offsets.
pub(super) fn remove_sources(xml: &[u8], removed: &[Rename<'_>]) -> Result<Vec<u8>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let offset = |r: &NsReader<&[u8]>| origin.offset(r.buffer_position()).ok_or_else(unsupported);
    let mut stack: Vec<(Role, Option<String>)> = Vec::new();
    let mut out = Vec::new();
    let mut from = 0;
    let mut replaced = None;
    loop {
        let start = offset(&reader)?;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_error| unsupported())?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let tag = if is_drawingml_chart_name(&ns, e.name(), local.as_ref()) {
                    local.as_ref()
                } else {
                    b""
                };
                if replaced == Some(stack.len()) && matches!(tag, b"numCache" | b"strCache") {
                    if e.attributes().next().is_some() {
                        return Err(unsupported());
                    }
                    if !empty {
                        skip_cache(&mut reader)?;
                    }
                    out.extend_from_slice(&xml[from..start]);
                    from = offset(&reader)?;
                    continue;
                }
                if empty {
                    continue;
                }
                if tag == b"f"
                    && let Some((role, Some(prefix))) = stack.last()
                {
                    let span = reader
                        .read_to_end(e.name())
                        .map_err(|_error| unsupported())?;
                    let inner = origin.offset(span.start).ok_or_else(unsupported)?
                        ..origin.offset(span.end).ok_or_else(unsupported)?;
                    let formula =
                        std::str::from_utf8(&xml[inner.clone()]).map_err(|_error| unsupported())?;
                    if deleted(
                        &quick_xml::escape::unescape(formula).map_err(|_error| unsupported())?,
                        removed,
                    ) {
                        let end = offset(&reader)?;
                        out.extend_from_slice(&xml[from..inner.start]);
                        out.extend_from_slice(b"#REF!");
                        out.extend_from_slice(&xml[inner.end..end]);
                        out.extend_from_slice(cache(*role, prefix).as_bytes());
                        from = end;
                        replaced = Some(stack.len());
                    }
                    continue;
                }
                let parent = stack.last().map_or(Role::Other, |(role, _)| *role);
                let (role, prefix) = match (tag, parent) {
                    (b"tx", _) => (Role::Text, None),
                    (b"cat" | b"xVal", _) => (Role::Categories, None),
                    (b"val" | b"yVal" | b"bubbleSize", _) => (Role::Values, None),
                    (b"strRef", Role::Text | Role::Categories)
                    | (b"numRef", Role::Values | Role::Categories) => {
                        let name = e.name();
                        let prefix =
                            std::str::from_utf8(&name.as_ref()[..name.as_ref().len() - tag.len()])
                                .map_err(|_error| unsupported())?;
                        (parent, Some(prefix.to_owned()))
                    },
                    _ => (Role::Other, None),
                };
                stack.push((role, prefix));
            },
            Event::End(_) => {
                if replaced == Some(stack.len()) {
                    replaced = None;
                }
                stack.pop();
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::GeneralRef(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::Comment(_) => {},
        }
    }
    out.extend_from_slice(&xml[from..]);
    Ok(out)
}

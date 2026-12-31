//! Chart data references whose source worksheet goes away.

use super::{Error, Result, excel_name_eq};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_ooxml_common::xml::{is_drawingml_chart_name, sheet_name::Rename};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
    reader::NsReader,
};

#[cold]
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
}

enum Node<'a> {
    Field(Role),
    Reference(Role, &'a str),
    Extensions,
    Extension,
    FormulaRef,
    Other,
}

const FILTER: &[u8] = b"http://schemas.microsoft.com/office/drawing/2012/chart";

fn deleted(text: &str, removed: &[Rename<'_>]) -> bool {
    let text = text.trim();
    if text.starts_with('[') {
        return false;
    }
    let (name, address) = litchi_sheet::names::split_pivot_source_name(text);
    name.is_some_and(|name| removed.iter().any(|r| excel_name_eq(&name, r.before)))
        && litchi_sheet::formula::text::parse_range(&address).is_some()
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
        Role::Categories => return String::new(),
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
                    || !matches!(
                        local.as_ref(),
                        b"formatCode" | b"ptCount" | b"pt" | b"v" | b"lvl"
                    )
                    || e.checked_attributes().any(|a| {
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

/// Splice just the formula text and adjacent cache at their source offsets.
#[cold]
pub(super) fn remove_sources(xml: &[u8], removed: &[Rename<'_>]) -> Result<Vec<u8>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let offset = |r: &NsReader<&[u8]>| origin.offset(r.buffer_position()).ok_or_else(unsupported);
    let mut stack = Vec::new();
    let mut out = Vec::new();
    let mut from = 0;
    let mut replaced: Option<(usize, String)> = None;
    loop {
        let start = offset(&reader)?;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_error| unsupported())?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let tag = match (ns, local.as_ref()) {
                    (
                        ResolveResult::Bound(Namespace(FILTER)),
                        tag @ (b"tx" | b"cat" | b"sqref" | b"formulaRef"),
                    ) => tag,
                    (ns, tag) if is_drawingml_chart_name(&ns, e.name(), tag) => tag,
                    _ => b"",
                };
                if replaced
                    .as_ref()
                    .is_some_and(|(depth, _)| *depth == stack.len())
                    && matches!(tag, b"numCache" | b"strCache" | b"multiLvlStrCache")
                {
                    if e.checked_attributes().next().is_some() {
                        return Err(unsupported());
                    }
                    if !empty {
                        skip_cache(&mut reader)?;
                    }
                    out.extend_from_slice(&xml[from..start]);
                    if let Some((_, cache)) = &mut replaced {
                        out.extend_from_slice(cache.as_bytes());
                        cache.clear();
                    }
                    from = offset(&reader)?;
                    continue;
                }
                if empty {
                    continue;
                }
                // Charts often use alternate content just for styles.
                // Leave both branches intact for the final reference check.
                if local.as_ref() == b"AlternateContent" {
                    reader
                        .read_to_end(e.name())
                        .map_err(|_error| unsupported())?;
                    continue;
                }
                // Excel puts filtered titles inside an extension. Their
                // cache still belongs to the enclosing DrawingML reference.
                let target = match (tag, stack.as_slice()) {
                    (b"f", [.., Node::Reference(role, prefix)]) => {
                        Some((role, prefix, stack.len()))
                    },
                    (
                        b"sqref",
                        [
                            ..,
                            Node::Reference(role, prefix),
                            Node::Extensions,
                            Node::Extension,
                            Node::FormulaRef,
                        ],
                    ) => Some((role, prefix, stack.len() - 3)),
                    _ => None,
                };
                if let Some((role, prefix, depth)) = target {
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
                        if replaced.is_some() {
                            return Err(unsupported());
                        }
                        out.extend_from_slice(&xml[from..inner.start]);
                        out.extend_from_slice(b"#REF!");
                        from = inner.end;
                        replaced = Some((depth, cache(*role, prefix)));
                    }
                    continue;
                }
                if stack.len() >= 256 {
                    return Err(unsupported());
                }
                stack.push(match (tag, stack.last()) {
                    (b"tx", _) => Node::Field(Role::Text),
                    (b"cat" | b"xVal", _) => Node::Field(Role::Categories),
                    (b"val" | b"yVal" | b"bubbleSize" | b"plus" | b"minus", _) => {
                        Node::Field(Role::Values)
                    },
                    (b"strRef", Some(Node::Field(role @ (Role::Text | Role::Categories))))
                    | (b"multiLvlStrRef", Some(Node::Field(role @ Role::Categories)))
                    | (b"numRef", Some(Node::Field(role @ (Role::Values | Role::Categories)))) => {
                        let len = e.name().as_ref().len() - tag.len();
                        let raw = xml
                            .get(start + 1..start + 1 + len)
                            .ok_or_else(unsupported)?;
                        let prefix = std::str::from_utf8(raw).map_err(|_error| unsupported())?;
                        Node::Reference(*role, prefix)
                    },
                    (b"extLst", _) => Node::Extensions,
                    (b"ext", _) => Node::Extension,
                    (b"formulaRef", _) => Node::FormulaRef,
                    _ => Node::Other,
                });
            },
            Event::End(_) => {
                if let Some((depth, cache)) = &replaced
                    && *depth == stack.len()
                {
                    out.extend_from_slice(&xml[from..start]);
                    out.extend_from_slice(cache.as_bytes());
                    from = start;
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn chart_splices_preserve_foreign_markup_and_unrelated_data() {
        let xml = br#"<chart xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:z="urn:foreign">
          <tx><strRef><f>'Q&amp;A'!$B$2</f><strCache><ptCount val="0"/></strCache></strRef></tx>
          <cat><multiLvlStrRef><f>'Q&amp;A'!$A$2:$B$5</f><multiLvlStrCache><lvl/></multiLvlStrCache></multiLvlStrRef></cat>
          <errBars><plus><numRef><f>'Q&amp;A'!$D$2:$D$5</f></numRef></plus></errBars>
          <val><numRef><f>Keep!$C$2:$C$5</f><numCache><z:ext/></numCache></numRef></val>
          <x:cat xmlns:x="http://schemas.microsoft.com/office/drawing/2012/chart"><strRef><extLst><ext><x:formulaRef><x:sqref>'Q&amp;A'!A1:A2</x:sqref></x:formulaRef></ext></extLst><strCache/></strRef></x:cat>
          <z:tx><z:strRef><z:f>'Q&amp;A'!B2</z:f></z:strRef></z:tx>
        </chart>"#;
        let removed = [Rename {
            before: "Q&A",
            after: "unused",
        }];
        let after = String::from_utf8(remove_sources(xml, &removed).unwrap()).unwrap();
        assert!(after.contains("<v>#REF!</v>"));
        assert!(after.contains("<multiLvlStrRef><f>#REF!</f></multiLvlStrRef>"));
        assert!(after.contains("<v>1</v>"));
        assert!(after.contains("<x:sqref>#REF!</x:sqref></x:formulaRef></ext></extLst></strRef>"));
        assert!(after.contains("<f>Keep!$C$2:$C$5</f><numCache><z:ext/></numCache>"));
        assert!(after.contains("<z:f>'Q&amp;A'!B2</z:f>"));
        let opaque = std::str::from_utf8(xml)
            .unwrap()
            .replace("<lvl/>", "<z:ext/>");
        assert!(remove_sources(opaque.as_bytes(), &removed).is_err());
    }
}

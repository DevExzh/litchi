//! A shared formula's followers are relative to the original master. A
//! deletion may remove that master or change only one follower's operands.

use super::{GridResult, Shift, body::Edits, guard, rules::Offsets, splice, unsupported};
use litchi_sheet::{Cell, Rect};
use quick_xml::{NsReader, events::Event};
use std::collections::HashMap;

type Follower = (std::ops::Range<usize>, std::ops::Range<usize>);

#[derive(Default)]
struct Group {
    master: Option<(Rect, Cell, String)>,
    members: Vec<(Cell, Option<Follower>)>,
    edits: Edits,
    changed: bool,
}

const SHARED: &str = "cannot resolve shared formula group";

pub(super) fn expand(
    bytes: &[u8],
    shift: Shift<'_>,
    sheet: &str,
    local: bool,
    max: usize,
) -> crate::Result<Option<Vec<u8>>> {
    if shift.context.is_none() || memchr::memmem::find(bytes, b"shared").is_none() {
        return Ok(None);
    }
    let groups = scan(bytes, shift, sheet, local, max).map_err(unsupported)?;
    let mut edits = Edits::default();
    for mut group in groups {
        if group.changed {
            edits.0.append(&mut group.edits.0);
        }
    }
    if edits.0.is_empty() {
        Ok(None)
    } else {
        splice(bytes, edits.0).map(Some)
    }
}

#[inline(never)]
fn scan(
    bytes: &[u8],
    shift: Shift<'_>,
    sheet: &str,
    local: bool,
    max: usize,
) -> GridResult<Vec<Group>> {
    let xml = std::str::from_utf8(bytes).map_err(|_| SHARED)?;
    let mut reader = NsReader::from_reader(bytes);
    let mut cell = None;
    let mut indexes = HashMap::<u32, usize>::new();
    let mut groups = Vec::<Group>::new();
    let mut size = bytes.len();
    loop {
        let start = bytes.len() - reader.get_ref().len();
        let (ns, event) = reader.read_resolved_event().map_err(|_| SHARED)?;
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Eof => break,
            Event::Start(t) | Event::Empty(t) => t,
            _ => continue,
        };
        if guard::main_namespace(guard::bound(ns)).is_none() {
            continue;
        }
        let span = |k| guard::attribute(bytes, start, &tag, k).map_err(|_| SHARED);
        match tag.local_name().as_ref() {
            b"c" => {
                cell = Some(span(b"r")?);
                continue;
            },
            b"f" if &xml[span(b"t")?] == "shared" => {},
            _ => continue,
        }
        guard::direct(&tag).map_err(|_| SHARED)?;
        let at = Cell::from_a1(&xml[cell.take().ok_or(SHARED)?]).map_err(|_| SHARED)?;
        let index = xml[span(b"si")?].parse().map_err(|_| SHARED)?;
        let position = *indexes.entry(index).or_insert_with(|| {
            groups.push(Group::default());
            groups.len() - 1
        });
        let group = &mut groups[position];
        let open = bytes.len() - reader.get_ref().len();
        let body = if empty {
            ""
        } else {
            let text = reader.read_text(tag.name()).map_err(|_| SHARED)?;
            &xml[open..open + text.len()]
        };
        let range = &xml[span(b"ref")?];
        if !range.is_empty() {
            let area = Rect::from_a1(range).map_err(|_| SHARED)?;
            if group.master.is_some() || !area.contains(at) || body.is_empty() || body.contains('<')
            {
                return Err(SHARED);
            }
            group.master = Some((
                area,
                at,
                quick_xml::escape::unescape(body)
                    .map_err(|_| SHARED)?
                    .into_owned(),
            ));
        } else if !body.is_empty() {
            return Err(SHARED);
        }
        // Strip only sharing metadata. Preserve all other formula attributes.
        for key in ["t", "si", "ref"] {
            let value = span(key.as_bytes())?;
            if !value.is_empty() {
                let from = xml[start..value.start].rfind(key).ok_or(SHARED)?;
                group.edits.remove(start + from..value.end + 1);
            }
        }
        let follower = if range.is_empty() {
            let name = start + 1..start + 1 + tag.name().as_ref().len();
            let end = bytes.len() - reader.get_ref().len();
            Some((open - 1 - usize::from(empty)..end, name))
        } else {
            None
        };
        group.members.push((at, follower));
    }
    // A producer can put the master after some or all of its followers.
    for group in &mut groups {
        let (area, origin, input) = group.master.as_ref().ok_or(SHARED)?;
        for (at, follower) in group.members.drain(..) {
            if !area.contains(at) {
                return Err(SHARED);
            }
            let (r, c) = (at.row().get(), at.column().get());
            let expr = crate::raw::formula::translate(
                input,
                origin.row().get(),
                origin.column().get(),
                r,
                c,
            );
            group.changed |= (local && shift.moves((r, c, r, c)))
                || Shift::formula(&expr, sheet, Some(local), &[(shift, Offsets::default())])?
                    .is_some();
            if let Some((span, name)) = follower {
                let name = xml.get(name).ok_or(SHARED)?;
                let text = litchi_core::xml::escape_xml(&expr);
                let replacement = format!(">{text}</{name}>");
                size = size.saturating_add(replacement.len());
                if size > max {
                    return Err("expanded shared formulas exceed the part size limit");
                }
                group.edits.push((span, replacement));
            }
        }
    }
    Ok(groups)
}

#[test]
fn followers_can_precede_a_master_inside_its_range() {
    let xml=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2"><f t="shared" si="7"/></c></row><row r="4"><c r="C4"><f t="shared" ref="B2:C5" si="7">LOG10 (B5)+$C4+D$6</f></c></row><row r="5"><c r="C5"><f t="shared" si="7"/></c></row></sheetData></worksheet>"#;
    let shift = Shift {
        context: None,
        band: Some(Rect::from_a1("A1").unwrap()),
        cuts: &[],
        rows: true,
        at: 0,
        count: 1,
        first_cut: 0,
        live: &[],
        insert: false,
    };
    let expanded = expand(xml, shift, "Data", true, 4096).unwrap().unwrap();
    let text = std::str::from_utf8(&expanded).unwrap();
    assert!(text.contains("LOG10 (A3)+$C2+C$6"), "{text}");
    assert!(text.contains("LOG10 (B6)+$C5+D$6"), "{text}");
}

#[test]
fn deleting_a_master_expands_followers_at_their_original_cells() {
    let xml=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="7">LOG10 (B4)+C2+$A$4</f></c></row><row r="4"><c r="B4"><f t="shared" si="7" ca="1"/></c></row></sheetData></worksheet>"#;
    let area = Rect::from_a1("B2").unwrap();
    let shift = Shift {
        context: None,
        cuts: &[],
        band: Some(area),
        at: 1,
        count: 1,
        first_cut: 1,
        insert: false,
        rows: true,
        live: &[],
    };
    let expanded = expand(xml, shift, "Sheet1", true, 4096).unwrap().unwrap();
    let after = super::xml::rewrite(
        &expanded,
        shift,
        Some((super::Change::Cells { area, up: true }, false)),
        "Sheet1",
        0,
        false,
    )
    .unwrap()
    .unwrap();
    let text = std::str::from_utf8(&after).unwrap();
    assert!(
        text.contains(r#"<c r="B3">"#) && text.contains(r#"ca="1">LOG10(B5)+C4+$A$4</f>"#),
        "{text}"
    );
    assert!(!text.contains("shared"));
}

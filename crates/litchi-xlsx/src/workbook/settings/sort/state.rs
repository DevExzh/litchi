//! Worksheet, auto-filter and table sort state (ECMA-376 §18.3.1.92).

use super::{Key, Rect, Result, Worksheet, refused, splice};
use crate::error::malformed;
use crate::part_edit::WorksheetLayout;
use crate::sort::{SortBy, SortState};
use crate::table;
use quick_xml::events::Event;
use std::fmt::Write;
use std::ops::Range;

impl SortState {
    /// The data rectangle and (column, descending) keys of an ordinary
    /// row sort. Custom lists and visual or case-sensitive sorts have no
    /// equivalent in the value-sort interface.
    pub fn row_keys(&self) -> Option<(Rect, Vec<(crate::ColumnIndex, bool)>)> {
        let area = Rect::from_a1(&self.ref_range).ok()?;
        if self.column_sort == Some(true)
            || self.case_sensitive == Some(true)
            || self.conditions.is_empty()
        {
            return None;
        }
        let mut keys = Vec::new();
        for key in &self.conditions {
            let col = Rect::from_a1(&key.ref_range).ok()?.start().column();
            if key.custom_list.is_some()
                || !matches!(key.sort_by, None | Some(SortBy::Value))
                || col < area.start().column()
                || col.get() >= area.end().1
                || keys.iter().any(|&(c, _)| c == col)
            {
                return None;
            }
            keys.push((col, key.descending.unwrap_or(false)));
        }
        Some((area, keys))
    }
}

impl Worksheet {
    /// The worksheet's sort state, including a sort nested in its auto-filter.
    pub fn sort_state(&self) -> Result<Option<SortState>> {
        read(crate::workbook::worksheet::xml(self)?)
    }
}

pub(crate) fn read(xml: &[u8]) -> Result<Option<SortState>> {
    if memchr::memmem::find(xml, b"sortState").is_none() {
        return Ok(None);
    }
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let decoder = reader.decoder();
    let mut depth = 0usize;
    let mut filter = false;
    let mut level = None;
    let mut state: Option<SortState> = None;
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.local_name();
                let main =
                    crate::raw::namespace::is_spreadsheetml_name(&ns, tag.name(), name.as_ref());
                if depth == 1 {
                    filter = main && name.as_ref() == b"autoFilter";
                }
                if main && name.as_ref() == b"sortState" && (depth == 1 || depth == 2 && filter) {
                    if state.is_some() {
                        return Err(refused("ambiguous worksheet sort state"));
                    }
                    state = Some(table::parse_sort_state(&tag, decoder)?);
                    level = start.then_some(depth + 1);
                } else if main
                    && name.as_ref() == b"sortCondition"
                    && level == Some(depth)
                    && let Some(state) = &mut state
                {
                    if state.conditions.len() == table::MAX_SORT_CONDITIONS {
                        return Err(refused("too many sort conditions"));
                    }
                    state
                        .conditions
                        .push(table::parse_sort_condition(&tag, decoder)?);
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                if level == Some(depth) {
                    level = None;
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| refused("invalid sort state nesting"))?;
            },
            Event::Eof => return Ok(state),
            _ => {},
        }
    }
}

pub(super) fn matches(area: Rect, saved: Rect) -> bool {
    area == saved
        || (area.union(saved) == area
            && area.columns() == saved.columns()
            && area.end() == saved.end()
            && saved.rows() + 1 == area.rows())
}

fn element(prefix: &str, area: Rect, keys: &[Key]) -> String {
    if keys.is_empty() {
        return String::new();
    }
    let mut out = format!(r#"<{prefix}sortState ref="{}">"#, area.a1());
    for &(col, descending) in keys {
        let col = col.a1();
        let first = area.start().row().get() + 1;
        let last = area.end().0;
        let dir = if descending { r#" descending="1""# } else { "" };
        write!(
            out,
            r#"<{prefix}sortCondition{dir} ref="{col}{first}:{col}{last}"/>"#
        )
        .expect("string");
    }
    write!(out, "</{prefix}sortState>").expect("string");
    out
}

pub(super) fn write(
    xml: &[u8],
    area: Rect,
    keys: &[Key],
    table: bool,
    filtered: bool,
) -> Result<Vec<u8>> {
    let layout = WorksheetLayout::for_settings(xml)?;
    let mut edits = Vec::<(Range<usize>, String)>::new();
    let mut direct = element(&layout.prefix, area, keys);
    if let Some(filter) = layout.child("autoFilter") {
        let span = filter.span.clone();
        let bytes = &xml[span.clone()];
        let nested = filtered && !table && !keys.is_empty();
        if bytes.ends_with(b"/>") {
            if nested {
                let name = std::str::from_utf8(
                    bytes[1..]
                        .split(|b| b" \t\r\n/".contains(b))
                        .next()
                        .unwrap_or_default(),
                )
                .map_err(malformed)?;
                edits.push((span.end - 2..span.end, format!(">{direct}</{name}>")));
            }
        } else {
            let inner = WorksheetLayout::scan(bytes)?;
            let at = inner
                .child("extLst")
                .map_or(inner.root_close, |c| c.span.start);
            let offset = span.start;
            let current = inner.child("sortState");
            if nested || current.is_some() {
                let span = current.map_or(at..at, |s| s.span.clone());
                edits.push((
                    offset + span.start..offset + span.end,
                    if nested {
                        direct.clone()
                    } else {
                        String::new()
                    },
                ));
            }
        }
        if nested {
            direct.clear();
        }
    }
    let at = if table {
        layout
            .child("tableColumns")
            .ok_or_else(|| refused("table has no columns"))?
            .span
            .start
    } else {
        layout.insertion("sortState")
    };
    let span = layout.child("sortState").map_or(at..at, |s| s.span.clone());
    edits.push((span, direct));
    splice(xml, edits)
}

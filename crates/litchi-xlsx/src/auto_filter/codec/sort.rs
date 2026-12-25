//! Standalone worksheet and table sorts use the same clauses as auto-filters.
use super::{
    Condition, MAX_FRAGMENT_BYTES, Range, Result, SortBy, State, XmlBuffer, invalid,
    parse_sort_state, push_sort, write_state,
};
use crate::sort::{SortCondition, SortState};
use quick_xml::{Reader, events::Event};

pub(crate) fn read(xml: &[u8]) -> Result<SortState> {
    let mut reader = Reader::from_reader(xml);
    let d = reader.decoder();
    let tag = match reader.read_event().map_err(crate::error::malformed)? {
        Event::Start(e) => e,
        _ => return Err(invalid("expected a sort with conditions")),
    };
    let mut builder = (0, parse_sort_state(&tag, d)?);
    let layout = crate::part_edit::WorksheetLayout::scan(xml)?;
    for child in layout.children {
        if child.name != b"sortCondition" {
            return Err(invalid("unsupported sort extension"));
        }
        let mut input = Reader::from_reader(&xml[child.span]);
        if let Event::Start(e) | Event::Empty(e) =
            input.read_event().map_err(crate::error::malformed)?
        {
            push_sort(&mut builder, &e, d)?;
        }
    }
    let s = builder.1;
    let mut state = SortState::new(s.reference.as_str());
    state.column_sort = Some(s.column_sort);
    state.case_sensitive = Some(s.case_sensitive);
    state.sort_method = s.sort_method;
    for c in s.conditions {
        if c.sort_by != SortBy::Value || c.custom_list.is_some() {
            return Err(invalid("unsupported sort criteria"));
        }
        let mut key = SortCondition::new(c.reference.as_str());
        key.descending = Some(c.descending);
        state.conditions.push(key);
    }
    Ok(state)
}

pub(crate) fn write(
    prefix: &str,
    area: crate::Rect,
    keys: &[(crate::ColumnIndex, bool)],
) -> Result<String> {
    if keys.is_empty() {
        return Ok(String::new());
    }
    let mut conditions = Vec::with_capacity(keys.len());
    for &(col, desc) in keys {
        let column = crate::Rect::new(
            crate::Address::new(area.start().row(), col),
            area.end().0,
            col.get() + 1,
        )?;
        conditions.push(Condition::new(
            Range::from_parsed(column.a1()),
            desc,
            SortBy::Value,
        ));
    }
    let state = State::new(
        Range::from_parsed(area.a1()),
        false,
        false,
        None,
        conditions,
    )?;
    let mut out = XmlBuffer::new(MAX_FRAGMENT_BYTES);
    write_state(&mut out, &state, prefix.as_bytes())?;
    String::from_utf8(out.finish()).map_err(crate::error::malformed)
}

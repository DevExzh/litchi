//! Database addresses are absolute in the grid. Conditions, sort keys and
//! subtotals use zero-based offsets from the first field of the range.

use super::{Action, Change, Grid, Origin, filtered, put, put_lines};
use crate::advanced::sheet_features::{
    Splice, address, attribute, invalid, invalid_error, is_element, parse_address, set_attr,
};
use crate::advanced::{Result, TABLE, replace_attribute_value};
use litchi_core::xml::escape_xml;

pub(super) fn replace(tag: &str, key: &str, value: &str) -> Result<String> {
    replace_attribute_value(tag, key, &crate::advanced::escape_attribute(value))
}

impl Grid<'_> {
    pub(super) fn databases(
        &self,
        change: Change<'_>,
        edits: &mut Vec<Splice>,
        mut results: Option<&mut super::results::Results<'_>>,
    ) -> Result<super::notes::Heights> {
        let Self {
            xml, spans, table, ..
        } = *self;
        let mut names = Vec::new();
        if matches!(change, Change::Copy(_)) {
            for s in spans
                .iter()
                .filter(|s| is_element(s, TABLE, "database-range"))
            {
                if let Some(name) = attribute(xml, s, b"table:name")? {
                    names.push(name.to_uppercase());
                }
            }
        }
        let mut clear = Vec::new();
        for (i, s) in spans.iter().enumerate() {
            if !is_element(s, TABLE, "database-range")
                || !s.parent.is_some_and(|p| {
                    is_element(&spans[p], TABLE, "database-ranges")
                        && spans[p].parent == spans[table].parent
                })
            {
                continue;
            }
            let target = "table:target-range-address";
            let Some((Some(owner), mut rect)) =
                attribute(xml, s, target.as_bytes())?.and_then(|v| parse_address(&v))
            else {
                if matches!(change, Change::Drop)
                    && !xml[s.start..s.tag_end].contains(&*escape_xml(self.sheet))
                {
                    continue;
                }
                return invalid("unsupported ODS database-range address");
            };
            // The filter and its field edits may precede the target tag.
            // Register the original bounds at that tag's own splice index.
            let mut register = |edit| -> Result<()> {
                if let Some(tracker) = results.as_deref_mut()
                    && let Some(name) = attribute(xml, s, b"table:name")?
                {
                    tracker.database(i, edit, &name, &owner, rect);
                }
                Ok(())
            };
            if owner != self.sheet {
                register(edits.len())?;
                if !matches!(change, Change::Copy(_) | Change::Reorder) {
                    self.side_ranges(i, change, false, edits)?;
                }
                continue;
            }
            let tag = &xml[s.start..s.tag_end];
            match change {
                Change::Drop => put(edits, s.start..s.end, String::new()),
                Change::Reorder => {},
                Change::Rename(name) | Change::Copy(name) => {
                    let mut out = replace(tag, target, &address(name, rect))?;
                    if matches!(change, Change::Copy(_)) {
                        if let Some(base) = attribute(xml, s, b"table:name")? {
                            let mut n = 2;
                            let mut new = format!("{base}_{n}");
                            while names.contains(&new.to_uppercase()) {
                                n += 1;
                                new = format!("{base}_{n}");
                            }
                            names.push(new.to_uppercase());
                            out = replace(&out, "table:name", &new)?;
                        }
                        let mut nested = Vec::new();
                        self.side_ranges(i, Change::Rename(name), true, &mut nested)?;
                        let mut cursor = s.tag_end;
                        for (range, tag) in nested {
                            out.push_str(&xml[cursor..range.start]);
                            out.push_str(
                                std::str::from_utf8(&tag)
                                    .map_err(|_| invalid_error("invalid filter XML"))?,
                            );
                            cursor = range.end;
                        }
                        out.push_str(&xml[cursor..s.end]);
                        put_lines(edits, s.end..s.end, out)?;
                    } else {
                        self.side_ranges(i, change, true, edits)?;
                        put(edits, s.start..s.tag_end, out);
                    }
                },
                Change::Line { .. } | Change::InsertRows(_) => {
                    let rows = change.rows() == Some(true);
                    let fields = rows
                        == (attribute(xml, s, b"table:orientation")?.as_deref() == Some("column"));
                    let (lo, hi) = if rows {
                        (rect.0, rect.2)
                    } else {
                        (rect.1, rect.3)
                    };
                    if let Some((first, last)) = change.range(lo, hi) {
                        if fields && self.fields(i, change, lo, first, last, edits)? {
                            clear.push((rect.0, rect.2));
                        }
                        self.side_ranges(i, change, true, edits)?;
                        register(edits.len())?;
                        if (first, last) != (lo, hi) {
                            if rows {
                                (rect.0, rect.2) = (first, last);
                            } else {
                                (rect.1, rect.3) = (first, last);
                            }
                            if rect.2 >= super::MAX_ROWS || rect.3 >= super::MAX_COLUMNS {
                                return invalid("ODS database-range would exceed the grid");
                            }
                            let out = replace(tag, target, &address(&owner, rect))?;
                            put(edits, s.start..s.tag_end, out);
                        }
                    } else {
                        register(edits.len())?;
                        clear.push((rect.0, rect.2));
                        put(edits, s.start..s.end, String::new());
                    }
                },
            }
        }
        let mut heights = super::notes::Heights::default();
        let captions =
            change.rows() == Some(false) && !clear.is_empty() && xml.contains(":annotation");
        if !clear.is_empty() {
            for r in super::row_runs(xml, spans, table)? {
                let s = &spans[r.span];
                if clear.iter().any(|&(a, b)| a <= r.first && r.first <= b)
                    && !matches!(change,Change::Line{rows:true,action:Action::Remove(at)} if at==r.first && r.repeat==1)
                    && filtered(xml, s)?
                {
                    if captions {
                        heights.record(
                            xml,
                            spans,
                            &r,
                            (r.first, r.repeat),
                            &super::super::Layout {
                                hidden: Some(false),
                                ..Default::default()
                            },
                        )?;
                    }
                    put(
                        edits,
                        s.start..s.tag_end,
                        set_attr(&xml[s.start..s.tag_end], "table:visibility", None)?,
                    );
                }
            }
        }
        Ok(heights)
    }

    // The criteria and result ranges may point to a different worksheet
    // from the database itself. A copy retargets only the copied fragment.
    fn side_ranges(
        &self,
        root: usize,
        change: Change<'_>,
        local: bool,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let Self { spans, xml, .. } = *self;
        for s in spans[root + 1..]
            .iter()
            .take_while(|s| s.start < spans[root].end)
        {
            if s.parent != Some(root)
                || !(is_element(s, TABLE, "filter") || is_element(s, TABLE, "sort"))
            {
                continue;
            }
            // Do not update a destination on a filter or sort just removed
            // along with its last field.
            if edits
                .iter()
                .rev()
                .take_while(|(r, _)| r.start > spans[root].start)
                .any(|(r, b)| b.is_empty() && r.contains(&s.start))
            {
                continue;
            }
            let mut tag = None;
            for key in [
                "table:target-range-address",
                "table:condition-source-range-address",
            ] {
                if let Some(old) = attribute(xml, s, key.as_bytes())? {
                    let new = self.addresses(
                        &old,
                        change,
                        Origin {
                            local,
                            ..Origin::default()
                        },
                        false,
                    )?;
                    if new != old {
                        tag = Some(replace(
                            tag.as_deref().unwrap_or(&xml[s.start..s.tag_end]),
                            key,
                            &new,
                        )?);
                    }
                }
            }
            if let Some(tag) = tag {
                put(edits, s.start..s.tag_end, tag);
            }
        }
        Ok(())
    }

    // Return whether the last active filter condition disappeared.
    fn fields(
        &self,
        root: usize,
        change: Change<'_>,
        old: u32,
        first: u32,
        last: u32,
        edits: &mut Vec<Splice>,
    ) -> Result<bool> {
        let Self { xml, spans, .. } = *self;
        let mut removed = 0;
        let mut cleared = false;
        for (i, s) in spans.iter().enumerate().skip(root + 1) {
            if s.start >= spans[root].end {
                break;
            }
            if s.start < removed || s.namespace.as_deref() != Some(TABLE) {
                continue;
            }
            let key = match s.local.as_str() {
                "subtotal-rule" => "table:group-by-field-number",
                "subtotal-field" | "filter-condition" | "sort-by" => "table:field-number",
                _ => continue,
            };
            let n = attribute(xml, s, key.as_bytes())?
                .and_then(|v| v.parse::<u32>().ok())
                .and_then(|v| old.checked_add(v))
                .ok_or_else(|| invalid_error("invalid ODS database field number"))?;
            if let Some((new, _)) = change
                .range(n, n)
                .filter(|(n, _)| (first..=last).contains(n))
            {
                if new - first != n - old {
                    let tag = replace(&xml[s.start..s.tag_end], key, &(new - first).to_string())?;
                    put(edits, s.start..s.tag_end, tag);
                }
            } else {
                let mut outer = &spans[i];
                while let Some(p) = outer.parent.filter(|&p| p != root) {
                    let parent = &spans[p];
                    if !xml[parent.tag_end..outer.start].trim().is_empty()
                        || !xml[outer.end..parent.close_start].trim().is_empty()
                    {
                        break;
                    }
                    outer = parent;
                }
                cleared |= outer.local == "filter";
                removed = outer.end;
                if edits.last().is_some_and(|(r, _)| r.start == outer.start) {
                    edits.pop();
                }
                put(edits, outer.start..outer.end, String::new());
            }
        }
        Ok(cleared)
    }
}

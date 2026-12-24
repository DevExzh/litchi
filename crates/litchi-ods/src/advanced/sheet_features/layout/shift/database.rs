//! Database addresses are absolute in the grid. Conditions, sort keys and
//! subtotals use zero-based offsets from the first field of the range.

use super::{Action, Change, Grid};
use crate::advanced::sheet_features::{
    Splice, address, attribute, invalid, invalid_error, is_element, parse_address, set_attr,
};
use crate::advanced::{Result, TABLE, replace_attribute_value};
use litchi_core::xml::escape_xml;

pub(super) fn replace(tag: &str, key: &str, value: &str) -> Result<String> {
    replace_attribute_value(tag, key, &escape_xml(value))
}

impl Grid<'_> {
    pub(super) fn databases(&self, change: Change<'_>, edits: &mut Vec<Splice>) -> Result<()> {
        let Self {
            xml, spans, table, ..
        } = *self;
        let mut names = std::collections::BTreeSet::new();
        if matches!(change, Change::Copy(_)) {
            for s in spans
                .iter()
                .filter(|s| is_element(s, TABLE, "database-range"))
            {
                if let Some(name) = attribute(xml, s, b"table:name")? {
                    names.insert(name.to_uppercase());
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
                return invalid("unsupported ODS database-range address");
            };
            if owner != self.sheet {
                continue;
            }
            let tag = &xml[s.start..s.tag_end];
            match change {
                Change::Drop => edits.push((s.start..s.end, Vec::new())),
                Change::Reorder => {},
                Change::Rename(name) | Change::Copy(name) => {
                    let mut out = replace(tag, target, &address(name, rect))?;
                    if matches!(change, Change::Copy(_)) {
                        if let Some(base) = attribute(xml, s, b"table:name")? {
                            let mut n = 2;
                            let mut new = format!("{base}_{n}");
                            while !names.insert(new.to_uppercase()) {
                                n += 1;
                                new = format!("{base}_{n}");
                            }
                            out = replace(&out, "table:name", &new)?;
                        }
                        out.push_str(&xml[s.tag_end..s.end]);
                        edits.push((s.end..s.end, super::compact(out)?));
                    } else {
                        edits.push((s.start..s.tag_end, out.into_bytes()));
                    }
                },
                Change::Line { rows, action } => {
                    let fields = rows
                        == (attribute(xml, s, b"table:orientation")?.as_deref() == Some("column"));
                    let (lo, hi) = if rows {
                        (rect.0, rect.2)
                    } else {
                        (rect.1, rect.3)
                    };
                    let header = !fields
                        && action == Action::Remove(lo)
                        && !matches!(
                            attribute(xml, s, b"table:contains-header")?.as_deref(),
                            Some("false" | "0")
                        );
                    // End the filter but keep a named database as a formula target.
                    let named = header
                        && attribute(xml, s, b"table:name")?
                            .is_some_and(|n| !n.starts_with("__Anonymous_"));
                    if let Some((first, last)) = action.range(lo, hi).filter(|_| !header || named) {
                        if fields && self.fields(i, action, lo, first, last, edits)? {
                            clear.push((rect.0, rect.2));
                        }
                        if (first, last) != (lo, hi) {
                            if rows {
                                (rect.0, rect.2) = (first, last);
                            } else {
                                (rect.1, rect.3) = (first, last);
                            }
                            if rect.2 >= super::MAX_ROWS || rect.3 >= super::MAX_COLUMNS {
                                return invalid("ODS database-range would exceed the grid");
                            }
                            let mut out = replace(tag, target, &address(&owner, rect))?;
                            if header {
                                clear.push((rect.0, hi));
                                out = set_attr(&out, "table:display-filter-buttons", None)?;
                                for child in spans[i + 1..].iter().take_while(|c| c.start < s.end) {
                                    if child.parent == Some(i) && is_element(child, TABLE, "filter")
                                    {
                                        edits.push((child.start..child.end, Vec::new()));
                                    }
                                }
                            }
                            edits.push((s.start..s.tag_end, out.into_bytes()));
                        }
                    } else {
                        clear.push((rect.0, rect.2));
                        edits.push((s.start..s.end, Vec::new()));
                    }
                },
            }
        }
        if !clear.is_empty() {
            for r in super::row_runs(xml, spans, table)? {
                let s = &spans[r.span];
                if clear.iter().any(|&(a, b)| a <= r.first && r.first <= b)
                    && !matches!(change,Change::Line{rows:true,action:Action::Remove(at)} if at==r.first && r.repeat==1)
                    && attribute(xml, s, b"table:visibility")?.as_deref() == Some("filter")
                {
                    edits.push((
                        s.start..s.tag_end,
                        set_attr(&xml[s.start..s.tag_end], "table:visibility", None)?.into_bytes(),
                    ));
                }
            }
        }
        Ok(())
    }

    // Return whether the last active filter condition disappeared.
    fn fields(
        &self,
        root: usize,
        action: Action,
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
            if let Some(new) = action.point(n).filter(|n| (first..=last).contains(n)) {
                if new - first != n - old {
                    let tag = replace(&xml[s.start..s.tag_end], key, &(new - first).to_string())?;
                    edits.push((s.start..s.tag_end, tag.into_bytes()));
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
                edits.push((outer.start..outer.end, Vec::new()));
            }
        }
        Ok(cleared)
    }
}

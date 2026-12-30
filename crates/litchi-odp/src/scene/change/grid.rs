//! Aligned edits of table declarations, rows and their covered cells.
use super::{
    Fragment, ObjectRef, Planner, Range, Result, StartTag, encode, invalid, missing, unsupported,
};
use crate::scene::{Table, parts};
use litchi_odf_common::namespace::TABLENS;

/// Which siblings a table edit addresses.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum GridAxis {
    /// Whole rows.
    Row,
    /// Column declarations and their cells in every row.
    Column,
    /// Cells in the specified zero-based row.
    Cell(usize),
}

/// A structural edit of a framed table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum GridEdit {
    /// Insert a blank row or column, or a cell holding this text.
    Insert(String),
    /// Delete a row or column, or shift cells left within a row.
    Remove,
    /// Move to a final zero-based position.
    Move(usize),
    /// Exchange with the element at this zero-based position.
    Swap(usize),
}

impl GridEdit {
    fn check(&self, index: usize, count: usize) -> Result<()> {
        if count == 0
            || index > count
            || index == count && !matches!(self, Self::Insert(_))
            || matches!(self,Self::Move(to)|Self::Swap(to) if *to>=count)
        {
            return Err(invalid("the ODP table position is outside the grid"));
        }
        Ok(())
    }

    fn reorder<T>(&self, items: &mut [T], from: usize) {
        match *self {
            Self::Move(to) if to > from => items[from..=to].rotate_left(1),
            Self::Move(to) => items[to..=from].rotate_right(1),
            Self::Swap(to) => items.swap(from, to),
            _ => {},
        }
    }
}

fn split_merge() -> litchi_core::Error {
    unsupported(
        "this edit splits a merged ODP cell; move the whole row or column outside the merge",
    )
}

impl Planner<'_> {
    pub(super) fn edit_grid(
        &mut self,
        object: &ObjectRef,
        axis: GridAxis,
        index: usize,
        edit: &GridEdit,
    ) -> Result<()> {
        let table = self
            .object(object)?
            .table()
            .ok_or_else(|| missing("table"))?;
        let rows = &table.rows;
        let width = table.columns;
        let height = rows.len();
        let horizontal = axis != GridAxis::Row;
        let n = if horizontal { width } else { height };
        edit.check(index, n)?;
        if matches!(axis, GridAxis::Cell(r) if r >= height) {
            return Err(missing("row"));
        }
        if matches!(edit, GridEdit::Remove) && n == 1 && !matches!(axis, GridAxis::Cell(_)) {
            return Err(unsupported(
                "remove the table instead of its last row or column",
            ));
        }
        if rows.is_empty()
            || width == 0
            || rows.iter().any(|r| {
                r.repeat() != 1 || r.cells.len() != width || r.cells.iter().any(|c| c.is_repeated())
            })
        {
            return Err(unsupported(
                "expand repeated rows and cells and complete the rectangular ODP table before editing its grid",
            ));
        }
        let tag = parts::start_tag(self.xml, table.range()).ok_or_else(|| missing("table tag"))?;
        let mut ns = crate::attributes::Cursor::new(self.xml).before(tag.start)?;
        ns.enter(&self.xml[tag]);
        let t = ns
            .prefix_for(TABLENS)
            .ok_or_else(|| unsupported("bind the table namespace on the ODP table"))?;
        let mut order: Vec<_> = (0..n).collect();
        edit.reorder(&mut order, index);
        let mut new_index = vec![0; n];
        for (new, &old) in order.iter().enumerate() {
            new_index[old] = new;
        }
        let mut covered = vec![false; if horizontal { height } else { width }];
        // Each anchor contributes at most one interval to the new line.
        // A permutation must preserve every rectangle and its top-left corner.
        let mut occupied = vec![0; width];
        // Column defaults are only needed for promotions. Build the index
        // once, including repeated declarations, rather than per anchor.
        let mut defaults = Vec::new();
        for (y, row) in rows.iter().enumerate() {
            for (x, cell) in row.cells.iter().enumerate() {
                if cell.is_covered() != (occupied[x] > y) {
                    return Err(split_merge());
                }
                if cell.is_covered() {
                    continue;
                }
                let w = cell.column_span() as usize;
                let h = cell.row_span() as usize;
                if w == 1 && h == 1 {
                    continue;
                }
                if w > width - x
                    || h > height - y
                    || w == 0
                    || h == 0
                    || occupied[x..x + w].iter().any(|&end| end > y)
                {
                    return Err(split_merge());
                }
                occupied[x..x + w].fill(y + h);
                let (a, b, other, dim) = if horizontal {
                    (x, x + w, y..y + h, "columns")
                } else {
                    (y, y + h, x..x + w, "rows")
                };
                if let GridAxis::Cell(r) = axis {
                    if !other.contains(&r) {
                        continue;
                    }
                    if h > 1
                        && match edit {
                            GridEdit::Insert(_) | GridEdit::Remove => index < b,
                            _ => new_index[a..b].iter().copied().ne(a..b),
                        }
                    {
                        return Err(split_merge());
                    }
                }
                let size = match edit {
                    GridEdit::Insert(_) if a < index && index < b => {
                        if matches!(axis, GridAxis::Cell(_)) {
                            return Err(split_merge());
                        }
                        covered[other].fill(true);
                        b - a + 1
                    },
                    GridEdit::Remove if a <= index && index < b && b - a > 1 => b - a - 1,
                    GridEdit::Move(_) | GridEdit::Swap(_)
                        if new_index[a..b]
                            .iter()
                            .copied()
                            .ne(new_index[a]..new_index[a] + b - a) =>
                    {
                        return Err(split_merge());
                    },
                    _ => continue,
                };
                let span =
                    parts::start_tag(self.xml, cell.range()).ok_or_else(|| missing("cell tag"))?;
                let raw = &self.xml[span.clone()];
                let tag = StartTag::parse(raw)?;
                let key = tag
                    .key_of_local(&format!("number-{dim}-spanned"))
                    .ok_or_else(split_merge)?;
                let value = (size > 1).then(|| size.to_string());
                if index == a {
                    // The visible anchor survives deletion of its leading line.
                    let promote = if horizontal {
                        &row.cells[x + 1]
                    } else {
                        &rows[y + 1].cells[x]
                    };
                    // Programs write a style on covered cells; it is never shown.
                    if !self.xml[promote.range()].ends_with("/>")
                        || parts::raw_attributes(&self.xml[promote.range()].as_bytes()[1..]).any(
                            |(key, _)| {
                                !std::str::from_utf8(key)
                                    .is_ok_and(|k| ns.matches(k, TABLENS, "style-name"))
                            },
                        )
                    {
                        return Err(unsupported(
                            "the covered cell to promote has its own content or attributes; remove the merge first",
                        ));
                    }
                    let mut changes = vec![(key.to_owned(), value)];
                    // The new row or column can have another default style.
                    let (new_y, new_x) = if horizontal { (y, x + 1) } else { (y + 1, x) };
                    if tag.key_of_local("style-name").is_none() {
                        if defaults.is_empty() {
                            for c in parts::table_columns(self.xml, table) {
                                defaults.extend(std::iter::repeat_n(
                                    c.range(),
                                    (c.repeat() as usize).min(width - defaults.len()),
                                ));
                            }
                        }
                        let default = |r: usize, c: usize| {
                            let row = parts::start_tag(self.xml, rows[r].range());
                            row.into_iter()
                                .chain(defaults.get(c).cloned())
                                .find_map(|tag| {
                                    parts::raw_attributes(
                                        &self.xml.as_bytes()[tag.start + 1..tag.end],
                                    )
                                    .find(|(key, value)| {
                                        key.ends_with(b":default-cell-style-name")
                                            && !value.is_empty()
                                    })
                                    .map(|(_, value)| value)
                                })
                        };
                        let old = default(y, x);
                        if old != default(new_y, new_x) {
                            changes.push((format!("{t}:style-name"), old.map(parts::unescape)));
                        }
                    }
                    let mut markup = tag.write(&changes, raw.ends_with("/>"), false);
                    markup.push_str(&self.xml[span.end..cell.range.end]);
                    let fragment = if !raw.ends_with("/>") && markup.contains(['\r', '\n']) {
                        Fragment::Retagged(Box::new((cell.range(), span.len(), markup)))
                    } else {
                        Fragment::Markup(markup)
                    };
                    self.push(promote.range(), fragment);
                } else {
                    self.tag(&span, key.to_owned(), value);
                }
            }
        }
        let empty = format!("<{t}:table-cell/>");
        let hidden = format!("<{t}:covered-table-cell/>");
        if !horizontal {
            let mut line = String::new();
            if matches!(edit, GridEdit::Insert(_)) {
                let like = rows[index.saturating_sub(1)].range();
                let like = parts::start_tag(self.xml, like).ok_or_else(|| missing("row tag"))?;
                line.push_str(&self.blank(like, t, "table-row"));
                line.push('>');
                for c in covered {
                    line.push_str(if c { &hidden } else { &empty });
                }
                line.push_str(&format!("</{t}:table-row>"));
            }
            self.line(
                &rows.iter().map(|r| r.range()).collect::<Vec<_>>(),
                index,
                edit,
                &order,
                line,
            );
            return Ok(());
        }
        let local = if let GridAxis::Cell(r) = axis {
            Some(r)
        } else {
            None
        };
        if local.is_none() || matches!(edit, GridEdit::Insert(_)) {
            self.columns(table, if local.is_some() { width } else { index }, edit, t)?;
        }
        for (r, row) in rows.iter().enumerate() {
            let cells: Vec<_> = row.cells.iter().map(|c| c.range()).collect();
            if local.is_some_and(|i| i != r) {
                if matches!(edit, GridEdit::Insert(_)) {
                    let at = cells[width - 1].end;
                    self.push(at..at, Fragment::Markup(empty.clone()));
                }
                continue;
            }
            let mut new = if covered[r] {
                hidden.clone()
            } else {
                empty.clone()
            };
            if let GridEdit::Insert(value) = edit
                && local.is_some()
                && !value.is_empty()
            {
                let p = self.text_prefix()?;
                new = format!(
                    "<{t}:table-cell><{p}:p>{}</{p}:p></{t}:table-cell>",
                    encode(p, value)?.markup
                );
            }
            self.line(&cells, index, edit, &order, new);
            if local.is_some() && matches!(edit, GridEdit::Remove) {
                let at = cells[width - 1].end;
                self.push(at..at, Fragment::Markup(empty.clone()));
            }
        }
        Ok(())
    }

    /// The open start tag of a new row or column with the styles of its neighbour.
    fn blank(&self, like: Range<usize>, prefix: &str, name: &str) -> String {
        let mut tag = format!("<{prefix}:{name}");
        for key in ["style-name", "default-cell-style-name"] {
            if let Some(value) = parts::property_value(&self.xml[like.clone()], prefix, key) {
                tag.push_str(&format!(
                    r#" {prefix}:{key}="{}""#,
                    super::escape_attribute(&value)
                ));
            }
        }
        tag
    }

    fn line(
        &mut self,
        slots: &[Range<usize>],
        index: usize,
        edit: &GridEdit,
        order: &[usize],
        new: String,
    ) {
        match edit {
            GridEdit::Insert(_) => {
                let at = slots
                    .get(index)
                    .map_or(slots[slots.len() - 1].end, |s| s.start);
                self.push(at..at, Fragment::Markup(new));
            },
            GridEdit::Remove => self.push(slots[index].clone(), Fragment::Delete),
            _ => {
                for (to, &from) in order.iter().enumerate() {
                    if to != from {
                        self.push(slots[to].clone(), Fragment::Relocated(slots[from].clone()));
                    }
                }
            },
        }
    }

    fn columns(&mut self, table: &Table, index: usize, edit: &GridEdit, t: &str) -> Result<()> {
        let columns = parts::table_columns(self.xml, table);
        if columns.iter().map(|c| c.repeat() as usize).sum::<usize>() != table.columns {
            return Err(unsupported("expand grouped ODP column declarations first"));
        }
        let mut ids = Vec::with_capacity(table.columns);
        for (i, c) in columns.iter().enumerate() {
            ids.extend(std::iter::repeat_n(i, c.repeat() as usize));
        }
        let like = columns[ids[index.saturating_sub(1).min(ids.len() - 1)]].range();
        match edit {
            GridEdit::Insert(_) => ids.insert(index, columns.len()),
            GridEdit::Remove => {
                ids.remove(index);
            },
            _ => edit.reorder(&mut ids, index),
        }
        let mut runs = ids.chunk_by(|a, b| a == b);
        for (slot, c) in columns.iter().enumerate() {
            let mut out = String::new();
            for run in runs.by_ref() {
                if let Some(src) = columns.get(run[0]) {
                    let raw = &self.xml[src.range()];
                    if !raw.ends_with("/>") {
                        return Err(unsupported(
                            "expand the nonempty ODP column declarations before reordering them",
                        ));
                    }
                    if run.len() == src.repeat() as usize {
                        out.push_str(raw);
                    } else {
                        let tag = StartTag::parse(raw)?;
                        if tag.key_of_local("id").is_some() {
                            return Err(unsupported(
                                "split the repeated column with an ID before editing it",
                            ));
                        }
                        let key = tag
                            .key_of_local("number-columns-repeated")
                            .ok_or_else(|| missing("column repeat"))?;
                        out.push_str(&tag.write(
                            &[(
                                key.to_owned(),
                                (run.len() > 1).then(|| run.len().to_string()),
                            )],
                            true,
                            false,
                        ));
                    }
                } else {
                    out.push_str(&self.blank(like.clone(), t, "table-column"));
                    out.push_str("/>");
                }
                if slot + 1 != columns.len() {
                    break;
                }
            }
            if out != self.xml[c.range()] {
                self.push(
                    c.range(),
                    if out.is_empty() {
                        Fragment::Delete
                    } else {
                        Fragment::Markup(out)
                    },
                );
            }
        }
        Ok(())
    }
}

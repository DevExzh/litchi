//! Plan database and range changes against the original worksheet spans.
//! Publish the plan together with the affected row, column or sheet.

use super::super::{after_rows, invalid, row_runs, set_attr, tag_parts};
use crate::advanced::{
    LogicalRowOperation, OFFICE, Result, Span, TABLE, sheet_copy_element_supported,
};
use crate::advanced::{
    SheetCopyNamespace, includes_name, sheet_copy_attribute_supported, sheet_copy_namespace,
};
use crate::worksheet::codec::write_rows_bounded;
use std::ops::Range;

pub(in crate::advanced) mod charts;
mod columns;
mod controls;
mod database;
mod insert;
mod merges;
pub(super) mod notes;
mod padding;
mod parts;
mod pictures;
mod recorded;
mod references;
mod removal;
pub(crate) mod results;
mod uncover;
use references::Origin;

use super::compact;
use crate::advanced::sheet_features::{self as sf, MAX_COLUMNS, MAX_ROWS, Splice};
use crate::document::ColumnEdit as Action;

#[derive(Clone, Copy)]
pub(in crate::advanced) enum Change<'a> {
    Line { rows: bool, action: Action },
    InsertRows(&'a [u32]),
    Rename(&'a str),
    Reorder,
    Drop,
    Copy(&'a str),
}

/// Add a replacement to the plan.
#[inline(never)]
fn put(edits: &mut Vec<Splice>, range: Range<usize>, text: String) {
    edits.push((range, text.into_bytes()));
}

/// Add table markup to the plan with equal lines joined.
#[inline(never)]
fn put_lines(edits: &mut Vec<Splice>, range: Range<usize>, text: String) -> Result<()> {
    edits.push((range, compact(text)?));
    Ok(())
}

/// Whether the filter hides a row.
#[inline(never)]
fn filtered(xml: &str, row: &Span) -> Result<bool> {
    Ok(sf::attribute(xml, row, b"table:visibility")?.as_deref() == Some("filter"))
}

impl Change<'_> {
    fn rows(self) -> Option<bool> {
        match self {
            Self::Line { rows, .. } => Some(rows),
            Self::InsertRows(_) => Some(true),
            _ => None,
        }
    }

    fn range(self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        match self {
            Self::InsertRows(at) => {
                let offset = |n| {
                    u32::try_from(at.partition_point(|&row| row <= n))
                        .ok()
                        .and_then(|count| n.checked_add(count))
                };
                Some((offset(lo)?, offset(hi)?))
            },
            Self::Line { action, .. } => action.range(lo, hi),
            _ => Some((lo, hi)),
        }
    }
}

impl Action {
    fn point(self, n: u32) -> Option<u32> {
        match self {
            Self::Insert(at) if at <= n => n.checked_add(1),
            Self::Remove(at) if n == at => None,
            Self::Remove(at) if n > at => Some(n - 1),
            Self::Move { from, to } if n == from => Some(to),
            Self::Move { from, to } if from < n && n <= to => Some(n - 1),
            Self::Move { from, to } if to <= n && n < from => Some(n + 1),
            _ => Some(n),
        }
    }

    fn range(self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        match self {
            Self::Remove(at) if lo == hi && lo == at => None,
            Self::Remove(at) => Some((lo - u32::from(at < lo), hi - u32::from(at <= hi))),
            Self::Insert(_) => Some((self.point(lo)?, self.point(hi)?)),
            Self::Move { from, to } if lo == hi && lo == from => Some((to, to)),
            Self::Move { from, to } if (lo..=hi).contains(&from) && (lo..=hi).contains(&to) => {
                Some((lo, hi))
            },
            Self::Move { from, to } => {
                let (a, b) = Self::Remove(from).range(lo, hi)?;
                Self::Insert(to).range(a, b)
            },
        }
    }
}

pub(in crate::advanced) struct Grid<'a> {
    pub(in crate::advanced) package: &'a sf::Archive,
    pub(in crate::advanced) xml: &'a str,
    pub(in crate::advanced) spans: &'a [Span],
    pub(in crate::advanced) table: usize,
    pub(in crate::advanced) sheet: &'a str,
}

#[derive(Default)]
struct Inserts {
    covered: merges::Covered,
    uncover: uncover::Uncover,
    notes: Option<notes::Offsets>,
}

impl Inserts {
    fn style(&self, at: u32) -> Option<&str> {
        self.notes.as_ref()?.style(at)
    }

    fn row(&self, at: u32, mut data: String) -> Result<String> {
        if let Some(name) = self.style(at)
            && let Some(end) = data.find('>')
        {
            data = set_attr(&data[..=end], "table:style-name", Some(name))? + &data[end + 1..];
        }
        self.covered.row(at, data)
    }
}

impl Grid<'_> {
    fn cell_position(
        &self,
        index: usize,
        positions: &mut Option<std::collections::BTreeMap<usize, (u32, u32)>>,
    ) -> Result<(u32, u32)> {
        if positions.is_none() {
            *positions = Some(sf::cell_positions(self.xml, self.spans, self.table)?);
        }
        positions
            .as_ref()
            .and_then(|p| p.get(&index).copied())
            .ok_or_else(|| sf::invalid_error("missing ODS anchor cell"))
    }

    /// A workbook without Calc views can have the same dependencies as one
    /// with settings.xml. Use the reference planner for either layout.
    pub(in crate::advanced) fn has_references(xml: &str, spans: &[Span]) -> bool {
        spans.iter().any(|s| {
            sf::drawing::grid_object(s)
                || sf::is_element(s, sf::DRAW, "object")
                || s.namespace.as_deref() == Some(OFFICE)
                    && matches!(s.local.as_str(), "forms" | "event-listeners" | "script")
                || s.namespace.as_deref() == Some(TABLE)
                    && match s.local.as_str() {
                        "database-ranges" | "named-range" | "named-expression"
                        | "content-validation" | "tracked-changes" => true,
                        "table-cell" | "covered-table-cell" => {
                            xml[s.start..s.tag_end].contains("table:formula")
                        },
                        _ => false,
                    }
        })
    }

    #[inline(never)]
    pub(in crate::advanced) fn plan(&self, change: Change<'_>) -> Result<Vec<Splice>> {
        self.plan_with_rows(change, &[]).map(|(edits, _)| edits)
    }

    fn plan_with_rows(
        &self,
        change: Change<'_>,
        added: &[crate::Row],
    ) -> Result<(Vec<Splice>, Inserts)> {
        if !matches!(change, Change::Drop)
            && self.spans.iter().any(sf::drawing::grid_object)
            && !self.package.standard_drawing_prefixes()
        {
            return Err(sf::drawing::unsupported_prefixes());
        }
        if change.rows().is_none()
            && !matches!(change, Change::Drop)
            && self
                .package
                .styles_xml()
                .is_some_and(|xml| xml.contains(":event-listeners") || xml.contains(":scripts>"))
        {
            return invalid("ODS sheet edit cannot update scripts or event listeners");
        }
        let mut edits = Vec::new();
        let inserts = if matches!(change, Change::Drop) {
            self.databases(change, &mut edits, None)?;
            self.removal(&mut edits)?;
            Inserts::default()
        } else {
            let parent = self.spans[self.table]
                .parent
                .ok_or_else(|| super::invalid_error("missing spreadsheet"))?;
            self.tags(
                self.xml,
                self.spans,
                change,
                Some(parent),
                &mut edits,
                added,
            )?
        };
        sf::sort_edits(&mut edits);
        Ok((edits, inserts))
    }

    #[inline(never)]
    fn tags(
        &self,
        xml: &str,
        spans: &[Span],
        change: Change<'_>,
        parent: Option<usize>,
        edits: &mut Vec<Splice>,
        added: &[crate::Row],
    ) -> Result<Inserts> {
        let mut inserts = Inserts::default();
        let sheet = &self.spans[self.table];
        let mut skip_until = 0;
        let mut row = 0u32;
        let mut column = 0u32;
        let mut deleted_row = false;
        let mut positions = None;
        let mut results = (parent.is_some()
            && change.rows().is_some()
            && xml.contains("table:formula")
            && sf::map_namespaces(xml, None))
        .then(results::Results::default);
        // Register database ranges first so explicit definitions win even
        // when they appear before the database catalog in the document.
        let heights = if parent.is_some() {
            self.databases(change, edits, results.as_mut())?
        } else {
            notes::Heights::default()
        };
        for (index, s) in spans.iter().enumerate() {
            if parent.is_some_and(|i| s.start >= spans[i].end) {
                break;
            }
            if change.rows().is_none() && parent.is_some() {
                if sf::is_element(s, TABLE, "tracked-changes") && s.parent == parent {
                    skip_until = s.end;
                    continue;
                }
                if s.namespace.as_deref() != Some(TABLE)
                    && self.control(
                        index,
                        change,
                        sheet.start <= s.start && s.start < sheet.end,
                        edits,
                    )?
                {
                    continue;
                }
            }
            if change.rows().is_none() && sf::is_element(s, OFFICE, "script") {
                // Calc emits an empty Basic library even in a macro-free FODS.
                if let Some(child) = spans.get(index + 1)
                    && child.parent == Some(index)
                    && sf::is_element(child, "http://openoffice.org/2004/office", "libraries")
                    && child.tag_end == child.end
                    && xml[s.tag_end..s.close_start].trim() == &xml[child.start..child.end]
                {
                    continue;
                }
                return invalid(
                    "ODS office:script can refer to the edited sheet. Detach the script before editing sheets",
                );
            }
            let map = sf::is_element(s, sf::STYLE, "map")
                && s.parent.and_then(|p| spans[p].parent).is_some_and(|p| {
                    sf::is_element(
                        &spans[p],
                        OFFICE,
                        if parent.is_some() {
                            "automatic-styles"
                        } else {
                            "styles"
                        },
                    )
                });
            if parent.is_none_or(|i| s.start <= spans[i].start) && !map {
                continue;
            }
            if s.start < skip_until {
                continue;
            }
            if sf::is_element(s, TABLE, "database-ranges") && s.parent == parent {
                skip_until = s.end;
                continue;
            }
            if s.namespace.as_deref() == Some(TABLE)
                && includes_name(
                    b"calculation-settings iteration named-expressions null-date",
                    s.local.as_bytes(),
                )
                || s.namespace.as_deref() == Some(OFFICE)
                    && s.local == "forms"
                    && s.tag_end == s.end
            {
                continue;
            }
            let selected = parent.is_some() && sheet.start <= s.start && s.start < sheet.end;
            if sf::is_element(s, TABLE, "shapes")
                || (s.namespace.as_deref() == Some(sf::DRAW)
                    && matches!(s.local.as_str(), "g" | "a")
                    && !xml[s.start..s.tag_end].contains("end-cell-address"))
            {
                continue;
            }
            if parent.is_some()
                && s.namespace.as_deref() == Some(sf::DRAW)
                && self.picture(index, change, selected, &mut positions, edits)?
            {
                skip_until = s.end;
                continue;
            }
            if sf::is_element(s, sf::TEXT, "a") {
                return invalid("ODS structural edit cannot update hyperlink targets");
            }
            let original = &xml[s.start..s.tag_end];
            let validation = s.namespace.as_deref() == Some(TABLE)
                && includes_name(
                    b"content-validations content-validation help-message error-message",
                    s.local.as_bytes(),
                );
            let conditional = s.namespace.as_deref() == Some(sf::CALCEXT)
                && includes_name(
                    b"conditional-formats conditional-format condition",
                    s.local.as_bytes(),
                );
            let named = sf::is_element(s, TABLE, "named-range")
                || sf::is_element(s, TABLE, "named-expression");
            let note = change.rows().is_some() && cell_note(spans, s);
            if !sheet_copy_element_supported(s)
                && !named
                && !map
                && !validation
                && !conditional
                && !note
            {
                if sf::is_element(s, OFFICE, "annotation")
                    && s.parent
                        .is_some_and(|p| sf::is_element(&spans[p], TABLE, "covered-table-cell"))
                {
                    return invalid(
                        "a merged cell covers an ODS note. Unmerge the cells before editing",
                    );
                }
                return invalid(format!("ODS structural edit cannot update '{}'", s.local));
            }
            let mut tag = None;
            if selected
                && s.local == "table-cell"
                && original.contains("-spanned")
                && let Some(rows) = change.rows()
            {
                tag = self.merge(index, rows, change, &mut positions, &mut inserts)?;
            }
            let attrs = tag_parts(original)?.1;
            let attr = |name: &str| {
                attrs
                    .iter()
                    .find(|(k, _)| k == name)
                    .map(|(_, v)| v.as_str())
            };
            let title = if named && selected {
                super::titles::local(xml, spans, s)
            } else {
                None
            };
            if title.is_some() && matches!(change, Change::Copy(_)) {
                // Only the destination fragment receives the new sheet name.
                continue;
            }
            if let (Some(axes), Some(rows)) = (title, change.rows()) {
                self.shift_title(s, axes, rows, change, edits)?;
                continue;
            }
            let mut deleted = false;
            if selected
                && let Change::Line {
                    rows,
                    action: Action::Remove(at),
                } = change
            {
                let advance = |n: &mut u32, key: &str| {
                    let count = attr(key).and_then(|v| v.parse().ok()).unwrap_or(1);
                    let gone = *n == at && count == 1;
                    *n = n.saturating_add(count);
                    gone
                };
                if s.local == "table-row" {
                    deleted_row = rows && advance(&mut row, "table:number-rows-repeated");
                    column = 0;
                } else if matches!(s.local.as_str(), "table-cell" | "covered-table-cell") {
                    deleted = deleted_row
                        || !rows && advance(&mut column, "table:number-columns-repeated");
                }
            }
            if let Some(results) = &mut results {
                results.collect(self, index, &attrs, change, edits.len(), deleted);
            }
            let mut origin = Origin {
                local: selected,
                fixed_offsets: named,
                planes: results.is_some()
                    && (matches!(s.local.as_str(), "table-cell" | "covered-table-cell") || named),
                deleted: None,
                owner: parent.and((named || validation || conditional || map).then_some(index)),
            };
            if map || validation || conditional || named {
                let base = attrs
                    .iter()
                    .find(|(k, _)| k.ends_with(":base-cell-address"))
                    .and_then(|(_, v)| sf::address_cell(v));
                if let Some((owner, (r, c))) = base {
                    if let Some(name) = owner {
                        origin.local = self.is_sheet(&name);
                    }
                    if let Change::Line { rows, action } = change {
                        let at = if rows { r } else { c };
                        // A rule anchored at a deleted or moved line still applies
                        // to the survivors, with the same relative offsets.
                        origin.fixed_offsets |= origin.local
                            && (matches!(action, Action::Move { .. })
                                || action == Action::Remove(at));
                    }
                }
            }
            for (key, value) in attrs {
                if !(key == "table:name" && s.start == sheet.start) && movable(&key, s) {
                    continue;
                }
                let new = match key.as_str() {
                    "table:name" if s.start == sheet.start => match change {
                        Change::Rename(name) => name.to_owned(),
                        _ => continue,
                    },
                    "table:name" if named || validation => continue,
                    "table:range-usable-as" if named => continue,
                    "style:apply-style-name" if map => continue,
                    "table:formula" if deleted => continue,
                    "table:content-validation-name" => continue,
                    "office:name" | "office:display" | "drawooo:display" | "draw:style-name" | "draw:text-style-name"
                    | "draw:caption-point-x" | "draw:caption-point-y"
                    | "svg:width" | "svg:height" if note => continue,
                    "svg:x" | "svg:y" if note => {
                        let rows = key == "svg:y";
                        if !selected || change.rows() != Some(rows) && !(rows && heights.moved()) { continue; }
                        let cell = s.parent.ok_or_else(|| sf::invalid_error("missing ODS note cell"))?;
                        let (row, col) = self.cell_position(cell, &mut positions)?;
                        if rows && heights.moved() {
                            heights.position(row,&value)?
                        } else {
                            notes::shift(&mut inserts.notes,self,change,rows,if rows {row} else {col},&value)?
                        }
                    },
                    _ if validation && includes_name(
                        b"table:allow-empty-cell table:display-list table:title table:message-type table:display",
                        key.as_bytes(),
                    ) => continue,
                    "calcext:apply-style-name" if conditional => continue,
                    "calcext:base-cell-address" | "table:base-cell-address" | "style:base-cell-address" => {
                        if origin.fixed_offsets && change.rows().is_some(){ continue; }
                        self.addresses(&value, change, origin, true)?
                    },
                    "calcext:target-range-address" if selected && matches!(change, Change::Line { action: Action::Remove(_), .. }) => {
                        let mut areas = sf::split_unquoted(&value, ' ');
                        areas.retain(|addr| {
                            let Some((owner, (a, b, c, d))) = sf::parse_address(addr) else {
                                return true;
                            };
                            let (lo, hi) = if change.rows() == Some(true) { (a, c) } else { (b, d) };
                            owner.is_some_and(|name| !self.is_sheet(&name))
                                || change.range(lo, hi).is_some()
                        });
                        if areas.is_empty() {
                            put(edits, s.start..s.end, String::new());
                            skip_until = s.end;
                            tag = None;
                            break;
                        }
                        self.addresses(&areas.join(" "), change, origin, false)?
                    },
                    "calcext:target-range-address" | "table:print-ranges" | "table:cell-range-address" => {
                        if selected && matches!(change, Change::Copy(_)) {
                            return invalid(format!("ODS sheet copy cannot retarget '{key}'"));
                        }
                        self.addresses(&value, change, origin, false)?
                    },
                    "table:formula" | "table:condition" | "calcext:value" | "style:condition" | "table:expression" => {
                        let mut origin = origin;
                        if key == "table:formula" && results.as_ref().is_some_and(|r| r.single_cell(index)) {
                            origin.deleted = Some("#REF!");
                        }
                        self.formula(&value, change, origin)?
                    },
                    "table:number-rows-spanned" | "table:number-columns-spanned" if s.local == "table-cell" => continue,
                    _ if key.ends_with("-spanned")
                        && (!selected || change.rows().is_none()) =>
                    {
                        continue;
                    },
                    _ => return invalid(format!("ODS structural edit cannot update '{key}'")),
                };
                if new != value {
                    tag = Some(database::replace(
                        tag.as_deref().unwrap_or(original),
                        &key,
                        &new,
                    )?);
                }
            }
            if let Some(tag) = tag {
                put(edits, s.start..s.tag_end, tag);
            }
        }
        // The existing limit applies to reference rewrites. Discarding
        // a result such as ROW() does not require rewriting its address.
        if !edits.is_empty() && !added.is_empty() && !matches!(added, [r] if r.repeat()==1) {
            return invalid("ODS range updates require a single logical row insertion");
        }
        if let Some(results) = results {
            results.finish(self, change, edits, added)?;
        }
        inserts.covered.sort()?;
        inserts.uncover.sort()?;
        Ok(inserts)
    }
}

pub(crate) use columns::column;

// Cell notes travel with their owning cell. Continue auditing the body
// so an embedded reference or a separate end marker still stops the edit.
fn cell_note(spans: &[Span], s: &Span) -> bool {
    use litchi_odf_common::namespace::{DCNS, METANS};
    let Some(p) = s.parent else {
        return false;
    };
    if sf::is_element(s, OFFICE, "annotation") {
        return sf::is_element(&spans[p], TABLE, "table-cell");
    }
    matches!(
        (s.namespace.as_deref(), s.local.as_str()),
        (Some(DCNS), "creator" | "date") | (Some(METANS), "date-string")
    ) && sf::is_element(&spans[p], OFFICE, "annotation")
}

fn movable(key: &str, s: &Span) -> bool {
    let Some((prefix, name)) = key.split_once(':') else {
        return key == "xmlns";
    };
    let namespace = match prefix {
        "table" => SheetCopyNamespace::Table,
        "office" => SheetCopyNamespace::Office,
        "text" => SheetCopyNamespace::Text,
        "calcext" => return name == "value-type",
        "xml" => SheetCopyNamespace::Xml,
        "xmlns" => return true,
        _ => return false,
    };
    !name.ends_with("-spanned")
        && sheet_copy_attribute_supported(
            sheet_copy_namespace(s.namespace.as_deref().unwrap_or_default().as_bytes()),
            s.local.as_bytes(),
            namespace,
            name.as_bytes(),
        )
}

pub(in crate::advanced) fn shift(
    source: &[u8],
    grid: Grid<'_>,
    operations: &[LogicalRowOperation],
    max: usize,
) -> Result<Vec<u8>> {
    let Grid {
        xml, spans, table, ..
    } = grid;
    if operations.len() > 1 {
        return insert::batch(source, &grid, operations, max);
    }
    let (index, insert, added) = match operations {
        [LogicalRowOperation::Move { at, count: 1, to }] => {
            let action = Action::Move {
                from: u32::try_from(*at).unwrap_or(u32::MAX),
                to: u32::try_from(*to).unwrap_or(u32::MAX),
            };
            let (mut edits, inserts) =
                grid.plan_with_rows(Change::Line { rows: true, action }, &[])?;
            grid.lines(
                &row_runs(xml, spans, table)?,
                action,
                columns::Runs::Rows(&inserts.uncover),
                after_rows(spans, table),
                edits.len(),
                &mut edits,
            )?;
            edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
            return grid.publish(source, Change::Line { rows: true, action }, edits, max);
        },
        [LogicalRowOperation::Insert { at, rows }] => {
            for row in rows {
                crate::advanced::audit_inserted_row(row)?;
            }
            let markup = match rows.as_slice() {
                [row] if row.cells.is_empty() && row.repeat() == 1 => {
                    super::super::row_markup(1, &[], "", None)
                },
                _ => write_rows_bounded(rows, max)?,
            };
            (*at, Some(markup), rows.as_slice())
        },
        [LogicalRowOperation::Remove { at, count: 1 }] => (*at, None, &[][..]),
        _ => return invalid("grouped sheets require a single row insertion or removal"),
    };
    let sheet = &spans[table];
    let rows = row_runs(xml, spans, table)?;
    let at = u32::try_from(index).map_err(|_| super::invalid_error("invalid row position"))?;
    let action = if insert.is_some() {
        Action::Insert(at)
    } else {
        Action::Remove(at)
    };
    let (mut edits, inserts) = grid.plan_with_rows(Change::Line { rows: true, action }, added)?;
    if let Some(end) = inserts.uncover.end() {
        let start = rows.partition_point(|r| r.first <= at);
        let stop = rows.partition_point(|r| r.first < end);
        inserts
            .uncover
            .rows(&grid, &rows[start..stop], &mut edits)?;
        sf::sort_edits(&mut edits);
    }
    let refs = edits.len();
    if let [row] = added
        && row.repeat() == 1
    {
        grid.reserve(&rows, MAX_ROWS - 1, at, &mut edits)?;
    }
    let total = rows.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    // A database may extend far beyond the last materialized row.
    if at >= total && (at > total || insert.is_none()) {
        if edits.is_empty() || at >= MAX_ROWS {
            return invalid(
                "the position is beyond the last stored row. Choose an existing row or append a row first",
            );
        }
        if insert.is_none() {
            return grid.publish(source, Change::Line { rows: true, action }, edits, max);
        }
    }
    if let Some(data) = &insert
        && inserts.style(at).is_none()
        && data == &sf::row_markup(1, &[], "", None)
        && let Some(prev) = rows.iter().find(|r| r.first.saturating_add(r.repeat) == at)
        && let s = &spans[prev.span]
        // A blank inside a title must not join the preceding non-title run.
        && !rows.iter().any(|run| {
            run.first == at && spans[run.span].parent.is_some_and(|p| {
                sf::is_element(&spans[p], TABLE, "table-header-rows")
            })
        })
        && prev.repeat < MAX_ROWS
        && s.parent == Some(table)
        && &xml[s.tag_end..s.end] == "<table:table-cell/></table:table-row>"
        && set_attr(&xml[s.start..s.tag_end], "table:number-rows-repeated", None)?
            == "<table:table-row>"
    {
        let tag = set_attr(
            &xml[s.start..s.tag_end],
            "table:number-rows-repeated",
            Some(&(prev.repeat + 1).to_string()),
        )?;
        put(&mut edits, s.start..s.tag_end, tag);
        return grid.publish(source, Change::Line { rows: true, action }, edits, max);
    }
    let mut markup = String::new();
    let range = if let Some(run) = rows.iter().find(|r| at < r.first + r.repeat) {
        let s = &spans[run.span];
        let mut start = spans[..run.span]
            .last()
            .filter(|prev| {
                prev.parent == s.parent
                    && super::is_element(prev, crate::advanced::TEXT, "soft-page-break")
            })
            .map_or(s.start, |prev| prev.start);
        let inner = columns::nested(s, &mut edits[..refs]);
        let repeat = |n, keep| grid.fragment(run, n, "table:number-rows-repeated", inner, keep);
        if let Some(mut data) = insert {
            if filtered(xml, s)? && data == sf::row_markup(1, &[], "", None) {
                data = data.replacen(
                    "<table:table-row>",
                    r#"<table:table-row table:visibility="filter">"#,
                    1,
                );
            }
            data = inserts.row(at, data)?;
            if run.first + run.repeat < MAX_ROWS && data == repeat(1, true)? {
                markup = repeat(run.repeat + 1, true)?;
                columns::consume(inner);
                s.start..s.end
            } else if at == run.first {
                markup = data;
                start..start
            } else {
                markup = repeat(at - run.first, true)?;
                markup.push_str(&data);
                let end = (run.first + run.repeat).min(MAX_ROWS - 1);
                if at < end {
                    markup.push_str(&repeat(end - at, false)?);
                }
                columns::consume(inner);
                s.start..s.end
            }
        } else if run.repeat > 1 {
            markup = repeat(run.repeat - 1, at != run.first)?;
            columns::consume(inner);
            s.start..s.end
        } else {
            // Removing a group's last member also removes its empty wrappers.
            let mut outer = s;
            while let Some(p) = outer.parent.filter(|&i| i != table) {
                let w = &spans[p];
                if !xml[w.tag_end..start].trim().is_empty()
                    || !xml[outer.end..w.close_start].trim().is_empty()
                {
                    break;
                }
                outer = w;
                start = w.start;
            }
            if total == 1 {
                markup = super::super::row_markup(1, &[], "", None);
            }
            start..outer.end
        }
    } else {
        let pos = after_rows(spans, table);
        markup = insert.unwrap_or_default();
        if at > total {
            markup.insert_str(0, &sf::row_markup(at - total, &[], "", None));
        }
        if sheet.tag_end == sheet.end {
            markup.insert_str(0, "<table:table-column/>");
        }
        let edit = super::super::drawing::insert(xml, sheet, pos, markup)?;
        edits.push(edit);
        return grid.publish(source, Change::Line { rows: true, action }, edits, max);
    };
    edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
    put_lines(&mut edits, range, markup)?;
    grid.publish(source, Change::Line { rows: true, action }, edits, max)
}

impl Grid<'_> {
    /// An inserted line goes inside the wrapper of the line that follows it.
    /// Count edits strictly before each boundary of the half-open title band.
    fn shift_title(
        &self,
        span: &Span,
        mut axes: super::titles::Axes,
        rows: bool,
        change: Change<'_>,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let axis = usize::from(rows);
        let Some(old) = axes[axis].as_ref() else {
            return Ok(());
        };
        let header = if rows {
            "table-header-rows"
        } else {
            "table-header-columns"
        };
        let runs = sf::line_runs(self.xml, self.spans, self.table, rows)?;
        let mut wrapped = runs.iter().filter(|r| {
            self.spans[r.span]
                .parent
                .is_some_and(|p| sf::is_element(&self.spans[p], TABLE, header))
        });
        let offset = |bound: u32| match change {
            Change::InsertRows(at) => bound.saturating_add(
                u32::try_from(at.partition_point(|&n| n < bound)).unwrap_or(u32::MAX),
            ),
            Change::Line {
                action: Action::Insert(at),
                ..
            } => bound.saturating_add(u32::from(at < bound)),
            Change::Line {
                action: Action::Remove(at),
                ..
            } => bound - u32::from(at < bound),
            Change::Line {
                action: Action::Move { from, to },
                ..
            } => {
                let put = to.saturating_add(u32::from(to > from));
                if runs.iter().any(|r| {
                    r.first <= from
                        && from < r.first.saturating_add(r.repeat)
                        && r.first <= put
                        && put <= r.first.saturating_add(r.repeat)
                }) {
                    bound
                } else {
                    bound - u32::from(from < bound) + u32::from(put < bound)
                }
            },
            _ => bound,
        };
        let new = if let Some(first) = wrapped.next() {
            let last = wrapped.next_back().unwrap_or(first);
            offset(first.first)..offset(last.first.saturating_add(last.repeat))
        } else {
            // Excel saves just a name. Its lines move like any other reference,
            // including when a single title moves to a new position.
            change
                .range(old.start, old.end - 1)
                .map_or(0..0, |(lo, hi)| lo..hi.saturating_add(1))
        };
        if new == *old {
            return Ok(());
        }
        if new.end > if rows { MAX_ROWS } else { MAX_COLUMNS } {
            return invalid("ODS print title would exceed the grid");
        }
        axes[axis] = (!new.is_empty()).then_some(new);
        if axes == [None, None] {
            put(
                edits,
                super::titles::removal(self.xml, self.spans, span),
                String::new(),
            );
        } else {
            let tag = super::titles::retarget(
                &self.xml[span.start..span.tag_end],
                self.sheet,
                &axes,
                span.local == "named-range",
            )?;
            put(edits, span.start..span.tag_end, tag);
        }
        Ok(())
    }
}

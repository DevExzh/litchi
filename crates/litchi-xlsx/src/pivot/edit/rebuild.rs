//! Write a report again with other fields, measures, filters or places.

use super::remove::{deselect, drop_cache, links, recalculate};
use super::{Element, Existing};
use crate::error::{Result, invalid};
use crate::part_edit::Staged;
use crate::pivot::create::{grid::Grid, occupied, parts, source::Source};
use crate::pivot::reader::reports::{apply, eager, table_names};
use crate::pivot::{Create, PivotFieldRole, Report};
use crate::raw::worksheet::edit::{Action, Payload, rewrite};
use crate::sheet::equivalent;
use crate::sheet::settings::{Commit, attrs};
use crate::{EditOptions, Package};
use litchi_opc::constants::relationship_type as rt;

/// Whether a request names the fields of a report.
fn same_axes(request: &Create, report: &Report) -> bool {
    let axis = |new: &[String], old: &[PivotFieldRole]| {
        new.len() == old.len()
            && (new.iter().zip(old)).all(|(new, old)| equivalent(new.trim(), old.field_name.trim()))
    };
    let table = &report.table;
    axis(&request.rows, &table.row_fields)
        && axis(&request.cols, &table.column_fields)
        && axis(&request.filters, &table.filter_fields)
}

/// Whether a request names the fields and measures of a report.
fn same(request: &Create, report: &Report) -> bool {
    let table = &report.table;
    same_axes(request, report)
        && request.values.len() == table.data_fields.len()
        && (request.values.iter().zip(&table.data_fields)).all(|((name, subtotal), old)| {
            equivalent(name.trim(), old.field_name.trim())
                && subtotal.to_pivot_value_function() == old.function
        })
}

impl Package {
    /// Change a PivotTable by zero-based worksheet and report index into the
    /// one a request describes. The fields and values of the request are
    /// complete lists. An empty source, an absent position and absent
    /// settings keep the present ones.
    ///
    /// A report with other fields, values, source or position is written
    /// again from the present cells of its source.
    ///
    /// # Errors
    ///
    /// Refuses reports with content that would be lost, missing fields and
    /// occupied destinations. No part is published on failure.
    pub fn change_pivot(
        &self,
        sheet: usize,
        index: usize,
        request: &Create,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut stage = Staged::new_with_options(self, "change_pivot", options)?;
        let owner = stage.worksheet(sheet)?;
        let present = |stage: &Staged| -> Result<Report> {
            let names = table_names(stage.opc().get_part(&owner)?.rels())?;
            let uri = names
                .get(index)
                .ok_or_else(|| invalid("missing pivot table"))?;
            let report = eager(stage.opc(), uri, "", &Default::default())?;
            if report.settings.layout.is_none() {
                return Err(crate::Error::PivotContent("too many field labels".into()));
            }
            Ok(report)
        };
        let book = self.workbook_ref();
        let before = Existing::read(&stage, book, sheet, index)?;
        let report = present(&stage)?;
        // A field's sort direction describes the whole request only when
        // every targeted field is ordered the same way.
        let requested = &request.selection;
        let current = &report.selection;
        let order = requested.order.unwrap_or_default();
        let same_order = requested.order.is_none()
            || (order == current.order.unwrap_or_default() && report.uniform_sort());
        let same_top =
            (!requested.clear_top && requested.top_n.is_none()) || requested.top_n == current.top_n;
        let same_filter = match requested.label_filter.as_deref() {
            None => true,
            Some("") => current.saved.is_none(),
            Some(text) => current.label_filter.as_deref() == Some(text),
        };
        let labels_changed = request
            .settings
            .repeat_labels
            .is_some_and(|on| Some(on) != report.settings.repeat_labels)
            || request
                .settings
                .blank_rows
                .is_some_and(|on| on != report.settings.blank_rows.unwrap_or(false));
        let settings_only = (request.displays.is_empty()
            || (report.displays_known && request.displays == report.displays))
            && request
                .settings
                .merge_labels
                .is_none_or(|value| value == report.settings.merge_labels.unwrap_or(false))
            && same_order
            && same_top
            && same_filter
            && request.source.is_empty()
            && request.position.is_none_or(|at| at == before.start())
            && same(request, &report);
        if settings_only && !labels_changed {
            apply(&mut stage, sheet, index, &request.settings, true)?;
            return Ok(Commit::new(stage.commit()?));
        }

        // The new report shows the subtotals of its own fields.
        let mut settings = request.settings.clone();
        let (mut outer, mut all) = (settings.subtotals.take(), settings.default_subtotal.take());
        // With other fields, the setting is for all of them as in a new report.
        if all.is_none() && !same_axes(request, &report) {
            all = outer.take();
        }
        // Named sources can be rebuilt directly, but the refresh-only
        // settings path requires an explicit worksheet range.
        let refresh = settings_only && report.table.source_name.is_none();
        let mut selection = report.selection;
        if !same_order {
            selection.order = (order != crate::pivot::Order::Manual).then_some(order);
        }
        if !same_top {
            selection.top_n = requested.top_n;
        }
        if !same_filter {
            selection.saved = None;
            selection.label_filter = requested
                .label_filter
                .as_ref()
                .filter(|v| !v.is_empty())
                .cloned();
        }
        apply(&mut stage, sheet, index, &settings, refresh)?;
        let pivot = Existing::read(&stage, book, sheet, index)?;
        let report = present(&stage)?;
        let target = (book.sheet(sheet)?).ok_or_else(|| invalid("missing worksheet"))?;
        pivot.ensure_free(&stage, book, sheet)?;
        occupied::ensure_unlocked(&target)?;
        let mut stored = pivot.stored(&stage, &target, &before.definition, &report)?;
        let new = &mut stored.request;
        if !request.source.is_empty() {
            new.source.clone_from(&request.source);
        }
        new.selection = selection;
        new.displays.clone_from(if request.displays.is_empty() {
            &report.displays
        } else {
            &request.displays
        });
        new.rows.clone_from(&request.rows);
        new.cols.clone_from(&request.cols);
        new.filters.clone_from(&request.filters);
        new.values.clone_from(&request.values);
        (new.settings.subtotals, new.settings.default_subtotal) = (outer, all);

        let mut source = Source::read(book, &target, new.source.trim(), &new.values)?;
        let old: Vec<_> = pivot.areas().collect();
        occupied::ensure_apart(&target, &source, &old)?;
        let anchor = request.position.unwrap_or(pivot.start());
        let grid = Grid::build(&source, new, &stored.keep, anchor)?;
        let merged = before
            .definition
            .flag("mergeItem", false)
            .then_some(before.table);
        occupied::ensure_empty(&target, &source, &grid.areas, &old, Some(index), merged)?;
        let mut cells = grid.cells;
        for area in old {
            for (at, cell) in target.cells(area)? {
                if let Some(action) = cells.get_mut(&at) {
                    // Leave the original cell, including any direct format, in
                    // place when a label edit keeps its content at this address.
                    if settings_only
                        && matches!(action.payload(), Some(Payload::Set(v)) if v.same_as_cell(cell))
                    {
                        cells.remove(&at);
                    } else {
                        action.merge(Action::reset_style());
                    }
                } else if !settings_only || !matches!(cell, crate::Cell::Empty) {
                    cells.insert(at, Action::Remove);
                }
            }
        }
        // A repeated label can occupy a cell covered by an old merge.
        let xml = stage.blob(&owner)?;
        let unmerged;
        let xml = if let Some(area) = merged {
            unmerged = super::remove::without_merges(xml, &target, &[area])?;
            &unmerged[..]
        } else {
            xml
        };
        let xml = rewrite(xml, target.name(), cells)?;
        stage.replace_blob(
            &owner,
            crate::pivot::create::add_merges(xml, target.name(), grid.merges)?,
        )?;
        deselect(&mut stage, &owner, &pivot.uri)?;

        let cache = &mut source.cache;
        cache.refresh_on_load = stored.refresh_on_load || labels_changed;
        [
            cache.created_version,
            cache.refreshed_version,
            cache.min_refreshable_version,
        ] = stored.versions;
        // A presentation edit keeps the cache, including Excel's inline
        // records, if the fresh axis member indices still denote the same items.
        let (id, uri) =
            if settings_only && compatible(&source, &stored.keep, &pivot.definition, &report) {
                (report.table.cache_id, stored.cache.clone())
            } else {
                parts::cache(&mut stage, book, source)?
            };
        if uri != stored.cache {
            for rel in links(stage.opc().get_part(&pivot.uri)?.rels(), &stored.cache) {
                stage
                    .opc_mut()?
                    .get_part_mut(&pivot.uri)?
                    .rels_mut()
                    .remove(&rel);
            }
            parts::link(&mut stage, &pivot.uri, &uri, rt::PIVOT_CACHE_DEFINITION)?;
            drop_cache(&mut stage, &stored.cache)?;
        }
        let body = grid.view.xml(&pivot.name, id, new)?;
        let xml = joined(
            stage.blob(&pivot.uri)?,
            &pivot.definition,
            &body,
            id,
            new.selection.order,
        )?;
        crate::source_limits::validate_xml_limits(&xml, stage.opc().read_limits())?;
        stage.replace_blob(&pivot.uri, xml)?;
        recalculate(&mut stage, book)?;
        Ok(Commit::new(stage.commit()?))
    }
}

/// The new fields and items in the old definition. Its root element, which
/// describes the view, its style and its extensions remain.
fn joined(
    old: &[u8],
    root: &Element,
    new: &str,
    cache: u32,
    order: Option<crate::pivot::Order>,
) -> Result<Vec<u8>> {
    let malformed = || invalid("expected the elements of a pivot table");
    let first = root.children.first().ok_or_else(malformed)?;
    let tail = (root.children.iter())
        .find(|child| matches!(&*child.name, "pivotTableStyleInfo" | "filters" | "extLst"));
    let tail = match tail {
        Some(child) => child.span.start,
        None => root
            .children
            .last()
            .map_or(first.span.end, |last| last.span.end),
    };
    let body = (new.find("<location").zip(new.rfind("<pivotTableStyleInfo")))
        .and_then(|(start, end)| new.get(start..end))
        .ok_or_else(malformed)?;
    let open = &old[root.span.start..first.span.start];
    let mut out = old[..root.span.start].to_vec();
    let mut changes = Vec::new();
    if root.number("cacheId") != Some(cache) {
        changes.push(("cacheId", Some(cache.to_string())));
    }
    if let Some(sort) = order
        && sort.custom() != root.flag("customListSort", true)
    {
        changes.push(("customListSort", Some(u8::from(sort.custom()).to_string())));
    }
    if changes.is_empty() {
        out.extend_from_slice(open);
    } else {
        out.extend(attrs(open, &changes)?);
    }
    out.extend_from_slice(body.as_bytes());
    let end = root.child("extLst").map_or_else(
        || root.children.last().map_or(tail, |last| last.span.end),
        |ext| ext.span.start,
    );
    if let Some(filters) = root.child("filters") {
        out.extend_from_slice(&old[tail..filters.span.start]);
        out.extend_from_slice(&old[filters.span.end..end]);
    } else {
        out.extend_from_slice(&old[tail..end]);
    }
    if let Some((_, filters)) = new.split_once("<filters ") {
        out.extend_from_slice(b"<filters ");
        out.extend_from_slice(
            filters
                .trim_end_matches("</pivotTableDefinition>")
                .as_bytes(),
        );
    }
    out.extend_from_slice(&old[end..]);
    Ok(out)
}

fn compatible(
    source: &Source,
    keep: &crate::pivot::create::keep::Keep,
    root: &Element,
    report: &Report,
) -> bool {
    use crate::pivot::create::source::identity;
    let names = &report.table.field_names;
    let columns = &source.cache.cache_fields;
    if columns.len() != names.len() {
        return false;
    }
    for ((column, name), field) in columns.iter().zip(names).zip(root.list("pivotFields")) {
        if &column.name != name {
            return false;
        }
        if field.attr("axis").is_none() {
            continue;
        }
        let Some(saved) = keep.fields.get(&crate::sheet::key(name)) else {
            return false;
        };
        let items = &column.shared_items;
        if saved.members.len() != items.len() {
            return false;
        }
        for (item, old) in field.list("items").iter().zip(&saved.members) {
            let Some(member) = item.number("x").and_then(|n| items.get(n as usize)) else {
                return false;
            };
            if identity(member) != *old {
                return false;
            }
        }
    }
    true
}

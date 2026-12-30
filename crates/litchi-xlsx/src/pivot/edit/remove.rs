//! Remove reports, the caches nobody else reads and what the sheet holds for them.

use std::collections::{BTreeMap, HashSet};
use std::ops::Range;

use super::{Existing, refused, tree::Element, tree::mark, uses};
use crate::error::{Result, invalid, malformed};
use crate::merge::overlaps;
use crate::part_edit::{Staged, is_referenced, remove_unreferenced};
use crate::raw::worksheet::edit::{Action, MergePlan, rewrite, rewrite_merges};
use crate::sheet::settings::Commit;
use crate::workbook::worksheet::related_names;
use crate::{Address, EditOptions, Package, Rect, Worksheet};
use litchi_ooxml_common::xml::attributes::first_wins;
use litchi_opc::constants::relationship_type as rt;
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::events::Event;

impl Package {
    /// Remove a PivotTable by zero-based worksheet and report index: the
    /// report, the cells and formats of its saved result, and its cache
    /// unless another report, a slicer or a timeline still uses it.
    ///
    /// # Errors
    ///
    /// Refuses a report that a slicer, timeline, pivot chart or
    /// GETPIVOTDATA formula uses, and a protected worksheet.
    pub fn remove_pivot(&self, sheet: usize, index: usize, options: EditOptions) -> Result<Commit> {
        let mut stage = Staged::new_with_options(self, "remove_pivot", options)?;
        let book = self.workbook_ref();
        let owner = stage.worksheet(sheet)?;
        let pivot = Existing::read(&stage, book, sheet, index)?;
        pivot.ensure_free(&stage, book, sheet)?;
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| invalid("missing worksheet"))?;
        let areas: Vec<_> = pivot.areas().collect();
        let xml = without_merges(stage.blob(&owner)?, &target, &areas)?;
        let xml = without_rules(xml, &areas)?;
        let xml = rewrite(&xml, target.name(), vacated(&target, &areas)?)?;
        stage.replace_blob(&owner, xml)?;
        unlink(&mut stage, &owner, &pivot.uri)?;
        crate::workbook::edit::arrays::invalidate_region(book, &mut stage, sheet, &areas)?;
        recalculate(&mut stage, book)?;
        Ok(Commit::new(stage.commit()?))
    }

    /// Remove the PivotTables of worksheets that are about to be removed.
    /// Their cells stay, since they go with the sheet.
    ///
    /// # Errors
    ///
    /// Refuses reports that a slicer, a timeline or a pivot chart on another
    /// sheet uses.
    pub fn remove_sheet_pivots(&self, sheets: &[usize], options: EditOptions) -> Result<Commit> {
        let mut stage = Staged::new_with_options(self, "remove_sheet_pivots", options)?;
        let book = self.workbook_ref();
        let mut found = Vec::new();
        let mut going = HashSet::new();
        let mut released = HashSet::new();
        for &position in sheets {
            let Some(sheet) = book.sheet(position)? else {
                continue;
            };
            let owner = sheet.part_uri();
            let rels = stage.opc().get_part(owner)?.rels();
            for uri in related_names(rels, &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE])? {
                found.push((position, sheet.name().to_owned(), owner.clone(), uri));
            }
            // The drawings of the sheet and their charts disappear as well.
            let mut open = vec![owner.clone()];
            while let Some(uri) = open.pop() {
                let Ok(part) = stage.opc().get_part(&uri) else {
                    continue;
                };
                for rel in part.rels().iter() {
                    if !rel.is_external()
                        && (rel.reltype().ends_with("/drawing")
                            || rel.reltype().ends_with("/chart"))
                        && let Ok(target) = rel.target_partname()
                        && going.insert(target.clone())
                    {
                        open.push(target);
                    }
                }
            }
            super::slicer::sheet::detach(&mut stage, owner, &mut released)?;
        }
        super::slicer::sheet::release(&mut stage, released)?;
        for (position, sheet, owner, uri) in found {
            // A definition that cannot be read has no name to look for.
            if let Ok(table) =
                crate::workbook::worksheet::parse_pivot(stage.opc().get_part(&uri)?.blob())
            {
                let tab = tab(&stage, position)?;
                let used = uses::filter(stage.opc(), tab, &table.name).or_else(|| {
                    uses::chart(stage.opc(), &sheet, &table.name, &going)
                        .then_some(uses::Use::Chart)
                });
                if let Some(used) = used {
                    return Err(refused(used.reason()));
                }
            }
            unlink(&mut stage, &owner, &uri)?;
        }
        Ok(Commit::new(stage.commit()?))
    }
}

impl Existing {
    /// Refuse while something outside the worksheet cells uses the report.
    pub(super) fn ensure_free(
        &self,
        stage: &Staged,
        book: &crate::Workbook,
        sheet: usize,
    ) -> Result<()> {
        let package = stage.opc();
        let used = uses::filter(package, tab(stage, sheet)?, &self.name).or_else(|| {
            if uses::chart(package, &self.sheet, &self.name, &HashSet::new()) {
                return Some(uses::Use::Chart);
            }
            uses::formula(book, package, self).then_some(uses::Use::Formula)
        });
        used.map_or(Ok(()), |used| Err(refused(used.reason())))
    }
}

/// The identifier by which slicers name a sheet.
pub(super) fn tab(stage: &Staged, position: usize) -> Result<u32> {
    let package = stage.opc();
    let book = package.main_document_part()?;
    let catalog = crate::raw::parse_catalog(book.blob(), &package.read_limits())?;
    let sheet = catalog.sheets.get(position);
    Ok(sheet.ok_or_else(|| invalid("missing worksheet"))?.sheet_id)
}

/// Let formulas that read the report be calculated again.
pub(in crate::pivot) fn recalculate(stage: &mut Staged, book: &crate::Workbook) -> Result<()> {
    let main = stage.opc().main_document_part()?;
    let uri = main.partname().clone();
    let xml = crate::raw::recalc::invalidate(main.blob())?;
    stage.replace_blob(&uri, xml)?;
    crate::workbook::edit::drop_chain(book, stage)
}

/// Remove the stored cells of a report with their formats.
pub(super) fn vacated(sheet: &Worksheet, areas: &[Rect]) -> Result<BTreeMap<Address, Action>> {
    let mut cells = BTreeMap::new();
    for area in areas {
        cells.extend(sheet.cells(*area)?.map(|(at, _)| (at, Action::Remove)));
    }
    Ok(cells)
}

/// Split the merged cells that a report made for its labels.
pub(super) fn without_merges(xml: &[u8], sheet: &Worksheet, areas: &[Rect]) -> Result<Vec<u8>> {
    let remove: Vec<_> = sheet
        .merges()?
        .filter(|range| areas.iter().any(|area| overlaps(*range, *area)))
        .collect();
    if remove
        .iter()
        .any(|range| !areas.iter().any(|area| area.union(*range) == *area))
    {
        return Err(refused("a merged range reaches out of the pivot table"));
    }
    rewrite_merges(
        xml,
        sheet.name(),
        MergePlan {
            remove,
            ..MergePlan::default()
        },
    )
}

/// Remove the conditional formats that belong to a report.
fn without_rules(mut xml: Vec<u8>, areas: &[Rect]) -> Result<Vec<u8>> {
    // Only pivot formats carry this attribute in a worksheet.
    let marked = |xml: &[u8]| {
        memchr::memmem::find_iter(xml, b"pivot")
            .any(|at| xml[at + 5..].trim_ascii_start().starts_with(b"="))
    };
    if !marked(&xml) {
        return Ok(xml);
    }
    let mark = mark(&xml);
    let layout = crate::part_edit::WorksheetLayout::for_settings(&xml[mark..])?;
    let mut spans = Vec::new();
    for child in &layout.children {
        let span = mark + child.span.start..mark + child.span.end;
        let body = &xml[span.clone()];
        if child.name == b"extLst" && marked(body) && extended(body, areas)? {
            return Err(refused(
                "an extended conditional format belongs to this pivot table; remove the format first",
            ));
        }
        if child.name != b"conditionalFormatting" {
            continue;
        }
        let rule = Element::parse(body)?;
        let ranges = rule.attr("sqref").unwrap_or_default();
        if rule.flag("pivot", false)
            && ranges.split_whitespace().all(|range| {
                Rect::from_a1(range).is_ok_and(|r| areas.iter().any(|area| overlaps(*area, r)))
            })
        {
            spans.push(span);
        }
    }
    for span in spans.into_iter().rev() {
        xml.drain(span);
    }
    Ok(xml)
}

/// Whether an extension list has a pivot format for a cell of the report.
fn extended(xml: &[u8], areas: &[Rect]) -> Result<bool> {
    let mut found = false;
    Element::parse(xml)?.walk(&mut |format| {
        if &*format.name != "conditionalFormatting" || !format.flag("pivot", false) {
            return;
        }
        // A range that cannot be read could cover any report.
        let text = format
            .child("sqref")
            .map(|ranges| String::from_utf8_lossy(&xml[ranges.span.clone()]));
        let mut ranges = text
            .as_deref()
            .and_then(|text| text.split(['<', '>']).nth(2))
            .unwrap_or_default()
            .split_whitespace()
            .peekable();
        found |= ranges.peek().is_none()
            || ranges.any(|range| {
                Rect::from_a1(range).map_or(true, |r| areas.iter().any(|area| overlaps(*area, r)))
            });
    });
    Ok(found)
}

/// Remove the elements `name` whose relationship is `id`.
fn without_reference(xml: &[u8], name: &[u8], id: &str) -> Result<Vec<u8>> {
    let mark = mark(xml);
    let mut reader = quick_xml::Reader::from_reader(&xml[mark..]);
    let mut spans: Vec<Range<usize>> = Vec::new();
    loop {
        let start = mark + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(malformed)?;
        let (tag, open) = match event {
            Event::Start(tag) => (tag, true),
            Event::Empty(tag) => (tag, false),
            Event::Eof => break,
            _ => continue,
        };
        // Nothing before the cells is large, and nothing after them matters.
        if tag.local_name().as_ref() == b"sheetData" {
            break;
        }
        let named = tag.local_name().as_ref() == name
            && first_wins(&tag)
                .flatten()
                .any(|a| a.key.local_name().as_ref() == b"id" && *a.value == *id.as_bytes());
        if named {
            if open {
                reader.read_to_end(tag.name()).map_err(malformed)?;
            }
            spans.push(start..mark + reader.buffer_position() as usize);
        }
    }
    let mut out = xml.to_vec();
    for span in spans.into_iter().rev() {
        out.drain(span);
    }
    Ok(out)
}

/// The relationships that lead to a part of the package.
pub(super) fn links(rels: &litchi_opc::Relationships, uri: &PackURI) -> Vec<String> {
    rels.iter()
        .filter(|rel| {
            !rel.is_external() && rel.target_partname().is_ok_and(|t| t.is_equivalent_to(uri))
        })
        .map(|rel| rel.r_id().to_owned())
        .collect()
}

/// Remove a saved selection inside the report, which would point nowhere.
pub(super) fn deselect(stage: &mut Staged, owner: &PackURI, uri: &PackURI) -> Result<()> {
    for id in links(stage.opc().get_part(owner)?.rels(), uri) {
        let xml = stage.blob(owner)?;
        if memchr::memmem::find(xml, b"pivotSelection").is_some() {
            let xml = without_reference(xml, b"pivotSelection", &id)?;
            stage.replace_blob(owner, xml)?;
        }
    }
    Ok(())
}

/// Remove a report part, its link from the sheet and its unused cache.
fn unlink(stage: &mut Staged, owner: &PackURI, uri: &PackURI) -> Result<()> {
    let caches: Vec<_> = stage
        .opc()
        .get_part(uri)?
        .rels()
        .iter()
        .filter(|rel| !rel.is_external() && rel.reltype().ends_with("/pivotCacheDefinition"))
        .filter_map(|rel| rel.target_partname().ok())
        .collect();
    deselect(stage, owner, uri)?;
    for id in links(stage.opc().get_part(owner)?.rels(), uri) {
        stage.opc_mut()?.get_part_mut(owner)?.rels_mut().remove(&id);
        stage.touch(owner);
    }
    stage.removed_links();
    remove(stage, uri)?;
    for cache in caches {
        drop_cache(stage, &cache)?;
    }
    Ok(())
}

fn remove(stage: &mut Staged, uri: &PackURI) -> Result<()> {
    remove_unreferenced(stage.opc_mut()?, uri);
    stage.touch(uri);
    Ok(())
}

/// Remove a cache and its records unless something still reads it.
pub(super) fn drop_cache(stage: &mut Staged, uri: &PackURI) -> Result<()> {
    let package = stage.opc();
    let main = package.main_document_part()?;
    let owner = main.partname().clone();
    let Ok(cache) = package.get_part(uri) else {
        return Ok(());
    };
    let records: Vec<_> = cache
        .rels()
        .iter()
        .filter(|rel| !rel.is_external())
        .filter_map(|rel| rel.target_partname().ok())
        .collect();
    let links = links(main.rels(), uri);
    if let Some(id) = links.first() {
        let xml = main.blob();
        let root = Element::parse(xml)?;
        let names = |entry: &Element| {
            let mut attrs = entry.attrs.iter();
            attrs.any(|(key, value)| key.ends_with(":id") && **value == **id)
        };
        // The extension list of the workbook names the caches that only
        // slicers and timelines read.
        let mut named = 0;
        root.walk(&mut |element| named += usize::from(names(element)));
        let list = root.child("pivotCaches");
        let entry = list.and_then(|list| list.children.iter().find(|entry| names(entry)));
        let (Some(list), Some(entry), 1, 1) = (list, entry, links.len(), named) else {
            return Ok(());
        };
        if filtered(package, entry.number("cacheId"), cache.blob()) {
            return Ok(());
        }
        let others = litchi_opc::Exclude::Owners(&[&owner]);
        if package.inbound(uri).excluding(others).any() {
            return Ok(());
        }
        // An empty list goes as well.
        let span = if list.children.len() == 1 {
            &list.span
        } else {
            &entry.span
        };
        let mut xml = xml.to_vec();
        xml.drain(span.clone());
        stage.replace_blob(&owner, xml)?;
        stage.opc_mut()?.get_part_mut(&owner)?.rels_mut().remove(id);
        stage.touch(&owner);
    }
    if is_referenced(stage.opc(), uri) {
        return Ok(());
    }
    remove(stage, uri)?;
    for part in records {
        remove(stage, &part)?;
    }
    Ok(())
}

/// Whether a slicer or timeline without a report reads the cache.
fn filtered(package: &OpcPackage, number: Option<u32>, cache: &[u8]) -> bool {
    let mut numbers: HashSet<_> = number.into_iter().collect();
    // Slicers use a second number, stored in the extension of the cache. The
    // rest of the cache can be large.
    for at in memchr::memmem::find_iter(cache, b"pivotCacheId") {
        let start = memchr::memrchr(b'<', &cache[..at]).unwrap_or(at);
        match Element::parse(&cache[start..]) {
            Ok(element) => numbers.extend(element.number("pivotCacheId")),
            // An unreadable number could be that of any slicer.
            Err(_) => return true,
        }
    }
    package
        .iter_parts()
        .filter(|part| {
            matches!(
                part.content_type(),
                crate::slicer_cache::SLICER_CACHE_CONTENT_TYPE
                    | crate::timelines::TIMELINE_CACHE_CONTENT_TYPE
            )
        })
        .any(|part| {
            let Ok(root) = package
                .get_part(part.partname())
                .map_err(Into::into)
                .and_then(|part| Element::parse(part.blob()))
            else {
                return true;
            };
            let mut found = false;
            root.walk(&mut |element| {
                found |= element
                    .number("pivotCacheId")
                    .is_some_and(|n| numbers.contains(&n));
            });
            found
        })
}

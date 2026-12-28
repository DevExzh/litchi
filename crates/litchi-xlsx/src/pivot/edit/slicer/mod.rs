//! One staged edit covers the slicer view, its cache, links and drawing.
mod cache;
mod frame;
mod links;
pub(super) mod sheet;

use super::tree::Element;
use crate::error::{Result, invalid, malformed};
use crate::part_edit::{Staged, exclusively_owned};
use crate::pivot::create::{bad, parts, unsupported};
use crate::sheet::equivalent;
use crate::sheet::settings::attrs;
use crate::slicer::{Change, Commit, Slicer};
use crate::slicer_cache::views::{
    SLICERS_CONTENT_TYPE, SLICERS_RELATIONSHIP_TYPE, parse_slicers_limited,
};
use crate::workbook::worksheet::related_names;
use crate::{Address, EditOptions, Package};
pub(crate) use frame::positions;
use litchi_opc::PackURI;

fn in_use(stage: &Staged, name: Option<&str>, cache: Option<&str>) -> Result<bool> {
    for part in stage
        .opc()
        .iter_parts()
        .filter(|p| p.content_type() == SLICERS_CONTENT_TYPE)
    {
        let views =
            parse_slicers_limited(stage.blob(part.partname())?, &stage.opc().read_limits())?;
        if views.slicers.iter().any(|v| {
            name.is_some_and(|s| equivalent(s, &v.name))
                || cache.is_some_and(|s| equivalent(s, &v.cache))
        }) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn attributes(view: &Slicer) -> [(&'static str, Option<String>); 6] {
    [
        ("name", Some(view.name.clone())),
        ("cache", Some(view.cache.clone())),
        ("caption", view.caption.clone()),
        ("rowHeight", Some(view.row_height.to_string())),
        ("columnCount", Some(view.column_count.to_string())),
        ("style", view.style.clone()),
    ]
}

fn builtin(name: &str) -> bool {
    ["SlicerStyleLight", "SlicerStyleDark"].iter().any(|p| {
        name.strip_prefix(p)
            .is_some_and(|s| matches!(s, "1" | "2" | "3" | "4" | "5" | "6"))
    })
}

fn label(s: &str, limit: usize) -> bool {
    !s.is_empty() && s.chars().count() <= limit && !s.chars().any(char::is_control)
}

impl Slicer {
    pub(crate) fn can_create(&self) -> bool {
        self.show_caption
            && !self.locked_position
            && self.start_item == 0
            && self.level == 0
            && !self.name.trim().is_empty()
            && label(&self.name, 255)
            && self.caption.as_deref().is_none_or(|c| label(c, 32767))
            && (1..=i32::MAX as u32).contains(&self.row_height)
            && self.style.as_deref().is_none_or(builtin)
    }
}

fn apply(stage: &Staged, view: &mut Slicer, change: &Change) -> Result<()> {
    if let Some(name) = &change.name {
        if name.trim().is_empty() || !label(name, 255) {
            return Err(bad("name", "invalid slicer name"));
        }
        if !equivalent(name, &view.name) && in_use(stage, Some(name), None)? {
            return Err(unsupported("name", "duplicate slicer name"));
        }
        view.name.clone_from(name);
    }
    if let Some(caption) = &change.caption {
        if !label(caption, 32767) {
            return Err(bad("caption", "invalid slicer caption"));
        }
        view.caption = Some(caption.clone());
    }
    if let Some(height) = change.row_height {
        if height == 0 || height > i32::MAX as u32 {
            return Err(bad("rowHeight", "invalid slicer row height"));
        }
        view.row_height = height;
    }
    if let Some(n) = change.column_count {
        if !(1..=20000).contains(&n) {
            return Err(bad("columnCount", "expected 1 to 20000 columns"));
        }
        view.column_count = n;
    }
    if let Some(name) = &change.style
        && view.style.as_ref() != Some(name)
    {
        if !builtin(name) {
            return Err(unsupported(
                "style",
                "use a built-in light or dark slicer style",
            ));
        }
        view.style = Some(name.clone());
    }
    Ok(())
}

// A sheet may have one set of views for tables and another for pivots.
// The public index spans all the parts in relationship order.
fn parts(stage: &Staged, sheet: &PackURI) -> Result<Vec<PackURI>> {
    let uris = related_names(
        stage.opc().get_part(sheet)?.rels(),
        &[SLICERS_RELATIONSHIP_TYPE],
    )?;
    for uri in &uris {
        if stage.opc().get_part(uri)?.content_type() != SLICERS_CONTENT_TYPE
            || !exclusively_owned(stage.opc(), [uri])?
        {
            return Err(unsupported("name", "ambiguous worksheet slicer parts"));
        }
    }
    Ok(uris)
}

fn table_caches(stage: &Staged) -> Result<std::collections::HashSet<Box<str>>> {
    let mut names = std::collections::HashSet::new();
    for uri in cache::caches(stage)? {
        let xml = stage.blob(&uri)?;
        if memchr::memmem::find(xml, b"tableSlicerCache").is_some() {
            let (name, b) = crate::slicer::binding(xml, None)?;
            if b.table {
                names.insert(crate::sheet::key(&name));
            }
        }
    }
    Ok(names)
}

impl Package {
    /// Add a worksheet slicer for a pivot, using zero-based sheet and report positions.
    /// Returns the reversible package edit and the zero-based slicer position.
    pub fn add_pivot_slicer(
        &self,
        sheet: usize,
        pivot: (usize, usize),
        field: &str,
        change: &Change,
        options: EditOptions,
    ) -> Result<(Commit, usize)> {
        let mut edit = self.edit_drawings_with_options(options)?;
        let stage = &mut edit.staged;
        let owner = stage.worksheet(sheet)?;
        let book = self.workbook_ref();
        crate::pivot::create::occupied::ensure_unlocked(
            &book
                .sheet(sheet)?
                .ok_or_else(|| invalid("missing worksheet"))?,
        )?;
        if crate::raw::catalog_edit::dialect(stage.opc().main_document_part()?.blob())?
            != crate::raw::catalog_edit::Dialect::Transitional
        {
            return Err(unsupported(
                "pivotTable",
                "slicer creation requires transitional XLSX",
            ));
        }
        let (cache, field) = cache::connect(stage, book, pivot.0, pivot.1, field)?;
        let mut view = Slicer::new("", cache, 225425);
        view.caption = Some(field);
        apply(stage, &mut view, change)?;
        if view.name.is_empty() {
            view.name.clone_from(&view.cache);
            if in_use(stage, Some(&view.name), None)? {
                return Err(bad("name", "supply a unique slicer name"));
            }
        }
        let item = String::from_utf8(attrs(
            format!(r#"<slicer xmlns="{}"/>"#, links::X14).as_bytes(),
            &attributes(&view),
        )?)
        .map_err(malformed)?;
        let tables = table_caches(stage)?;
        let mut sizes = Vec::new();
        let mut index = 0;
        let mut owned = None;
        for uri in parts(stage, &owner)? {
            let views = parse_slicers_limited(stage.blob(&uri)?, &stage.opc().read_limits())?;
            sizes.push(views.slicers.len());
            index += views.slicers.len();
            if views
                .slicers
                .iter()
                .all(|v| !tables.contains(&crate::sheet::key(&v.cache)))
            {
                owned = Some((uri, index));
            }
        }
        let added = if let Some((uri, index)) = owned {
            let xml = stage.blob(&uri)?;
            let root = Element::parse(xml)?;
            let updated = links::append(xml, &root, &item)?;
            parse_slicers_limited(&updated, &stage.opc().read_limits())?;
            stage.replace_blob(&uri, updated)?;
            index
        } else {
            let xml = format!(r#"<slicers xmlns="{}">{item}</slicers>"#, links::X14);
            let uri = parts::part(stage, "/xl/slicers/slicer", SLICERS_CONTENT_TYPE, xml)?;
            links::link(stage, &owner, &uri, false, true)?;
            // A new relationship can sort before the table's existing
            // relationship. The public path follows that order.
            if sizes.is_empty() {
                0
            } else {
                let preceding = parts(stage, &owner)?
                    .iter()
                    .take_while(|p| **p != uri)
                    .count();
                sizes.into_iter().take(preceding).sum()
            }
        };
        let at = change
            .position
            .unwrap_or(Address::at(1, 7 + 4 * (index as u32 % 4093))?);
        frame::add(&mut edit, sheet, &view.name, at)?;
        Ok((Commit::new(edit.staged.commit()?), added))
    }

    /// Change a slicer by zero-based worksheet and view index. Passing no
    /// change removes the view and releases its unshared pivot slicer cache.
    pub fn edit_slicer(
        &self,
        sheet: usize,
        index: usize,
        change: Option<&Change>,
        pivot: Option<(usize, usize)>,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut edit = self.edit_drawings_with_options(options)?;
        let stage = &mut edit.staged;
        let owner = stage.worksheet(sheet)?;
        let book = self.workbook_ref();
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| invalid("missing worksheet"))?;
        let mut local = index;
        let mut found = None;
        for uri in parts(stage, &owner)? {
            let mut views =
                parse_slicers_limited(stage.blob(&uri)?, &stage.opc().read_limits())?.slicers;
            if local < views.len() {
                let old = views.remove(local);
                found = Some((uri, old, views.is_empty()));
                break;
            }
            local -= views.len();
        }
        let (uri, old, last) = found.ok_or_else(|| invalid("missing slicer"))?;
        if table_caches(stage)?.contains(&crate::sheet::key(&old.cache)) {
            return Err(unsupported(
                "edit_slicer",
                "a table slicer cannot be changed or removed",
            ));
        }
        let root = Element::parse(stage.blob(&uri)?)?;
        let item = root
            .children
            .get(local)
            .filter(|e| e.attr("name") == Some(old.name.as_str()))
            .ok_or_else(|| invalid("ambiguous slicer"))?;
        if let Some(change) = change {
            let mut view = old.clone();
            apply(stage, &mut view, change)?;
            if let Some((tab, report)) = pivot {
                let control = target
                    .slicer_controls()?
                    .into_iter()
                    .nth(index)
                    .and_then(|v| v.binding)
                    .filter(|v| v.pivot_table.is_some())
                    .ok_or_else(|| {
                        unsupported("pivotTable", "the slicer needs a single pivot source")
                    })?;
                view.cache = cache::connect(stage, book, tab, report, &control.field)?.0;
            }

            if view != old {
                let xml = stage.blob(&uri)?;
                let mut changes = Vec::new();
                for ((key, v), (_, before)) in attributes(&view).into_iter().zip(attributes(&old)) {
                    if v != before {
                        changes.push((key, v));
                    }
                }
                let tag = attrs(&xml[item.span.clone()], &changes)?;
                let mut bytes = xml.to_vec();
                bytes.splice(item.span.clone(), tag);
                stage.replace_blob(&uri, bytes)?;
                if old.cache != view.cache {
                    cache::release(stage, &old.cache)?
                }
            }
            let moved = (change.name.is_some() || change.position.is_some())
                && frame::change(
                    &mut edit,
                    sheet,
                    &old.name,
                    Some(&view.name),
                    change.position,
                    old.locked_position,
                )?;
            if view != old || moved {
                crate::pivot::create::occupied::ensure_unlocked(&target)?;
            }
        } else {
            crate::pivot::create::occupied::ensure_unlocked(&target)?;
            if last {
                links::link(stage, &owner, &uri, false, false)?;
            } else {
                let mut bytes = stage.blob(&uri)?.to_vec();
                bytes.drain(item.span.clone());
                stage.replace_blob(&uri, bytes)?;
            }
            cache::release(stage, &old.cache)?;
            frame::change(&mut edit, sheet, &old.name, None, None, false)?;
        }
        Ok(Commit::new(edit.staged.commit()?))
    }
}

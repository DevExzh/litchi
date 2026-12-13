//! XLSB and XLSX share the SpreadsheetDrawing and chart part grammars.
//! Use the SpreadsheetML authoring codec for those parts, then bind each
//! drawing to its freshly authored binary worksheet with BrtDrawing.

use std::collections::{BTreeMap, HashSet};

use crate::report::Recorder;
use crate::sheet::{model, opc_source_limits, xlsx};
use litchi_opc::{OpcPackage, PackURI, constants::relationship_type as rt};
use litchi_xlsb::Package;
use litchi_xlsb::raw::{Cursor, Encoder, Limits, Records, kind};
use litchi_xlsx::authoring::{ObjectParts, PivotParts};

/// The worksheet part of each authored BrtBundleSh, keyed by the tab name
/// in the BIFF12 record. The relationship id is local to the workbook.
fn worksheets(package: &OpcPackage) -> Option<BTreeMap<String, PackURI>> {
    let book = package.main_document_part().ok()?;
    let mut sheets = BTreeMap::new();
    for record in Records::new(book.blob(), Limits::DEFAULT) {
        let record = record.ok()?;
        if record.kind() != kind::BUNDLE_SH {
            continue;
        }
        let mut cursor = Cursor::new(record.payload(), "BrtBundleSh", Limits::DEFAULT);
        cursor.skip(8).ok()?;
        let id = cursor.read_wide_string().ok()?;
        let name = cursor.read_wide_string().ok()?;
        cursor.finish().ok()?;
        let rel = book.rels().get(&id)?;
        if rel.reltype() == rt::WORKSHEET
            && sheets.insert(name, rel.target_partname().ok()?).is_some()
        {
            return None;
        }
    }
    Some(sheets)
}

/// In the newly written worksheet this block follows the cell table. Row
/// indexes refer to earlier bytes and do not move. Keep a VML note drawing
/// separate from the SpreadsheetDrawing part.
fn link_sheet(
    package: &mut OpcPackage,
    sheet: &PackURI,
    drawing: &PackURI,
    legacy: bool,
) -> Option<()> {
    let (record, relation) = if legacy {
        (kind::LEGACY_DRAWING, rt::VML_DRAWING)
    } else {
        (kind::DRAWING, rt::DRAWING)
    };
    let part = package.get_part_mut(sheet).ok()?;
    if part.rels().iter().any(|rel| rel.reltype() == relation) {
        return None;
    }
    let id = part.relate_to(&drawing.relative_ref(sheet.base_uri()), relation);
    let mut payload = Vec::new();
    Encoder::new(&mut payload, Limits::DEFAULT)
        .write_wide_string(&id)
        .ok()?;
    let data = part.blob();
    let mut insertion = None;
    let mut after_cells = false;
    for r in Records::new(data, Limits::DEFAULT) {
        let r = r.ok()?;
        match r.kind() {
            k if k == record => return None,
            kind::END_SHEET_DATA => after_cells = true,
            kind::LEGACY_DRAWING
            | kind::LEGACY_DRAWING_HF
            | kind::BEGIN_LIST_PARTS
            | kind::END_SHEET
                if after_cells && insertion.is_none() =>
            {
                insertion = Some(r.offset())
            },
            _ => {},
        }
    }
    let (before, after) = data.split_at(insertion?);
    let mut updated = Vec::new();
    updated
        .try_reserve_exact(data.len().checked_add(payload.len() + 6)?)
        .ok()?;
    updated.extend_from_slice(before);
    Encoder::new(&mut updated, Limits::DEFAULT)
        .write_record(record, &payload)
        .ok()?;
    updated.extend_from_slice(after);
    package
        .replace_part_payloads(vec![(sheet.clone(), updated)])
        .ok()
}

pub(in crate::sheet) struct Hosts {
    sheets: model::Workbook,
    drawings: usize,
}

/// The XML author needs only the drawing hosts and the comment locations.
/// The binary grid and string table can be released before writing these.
pub(in crate::sheet) fn hosts(names: Vec<String>, source: model::Workbook) -> Hosts {
    let drawings = names.len();
    let mut sheets = model::Workbook::default();
    let positions = names
        .iter()
        .enumerate()
        .map(|(i, n)| (n.clone(), i))
        .collect::<BTreeMap<_, _>>();
    sheets.sheets = names.into_iter().map(model::Sheet::new).collect();
    for sheet in source.sheets {
        if sheet.comments.is_empty() {
            continue;
        }
        if let Some(&index) = positions.get(&sheet.name) {
            sheets.sheets[index].comments = sheet.comments;
        } else {
            let mut host = model::Sheet::new(sheet.name);
            host.comments = sheet.comments;
            sheets.sheets.push(host);
        }
    }
    Hosts { sheets, drawings }
}

/// Import only the closed drawing graph created here. An unsupported graph,
/// conflict or limit leaves the caller free to retain the original typed
/// drawing omissions. No source package part or relationship is copied.
pub(in crate::sheet) fn attach(
    target: Package,
    hosts: Hosts,
    objects: ObjectParts,
    recorder: &mut Recorder<'_>,
) -> Option<Package> {
    if hosts.sheets.sheets.is_empty() {
        return Some(target);
    }
    // The authoring pass needs only the object hosts. In particular it
    // never duplicates the original cell grid, strings, styles or formulas.
    let Hosts {
        sheets: hosts,
        drawings,
    } = hosts;
    let bytes = xlsx::write::write(&hosts, PivotParts::default(), objects, recorder).ok()?;
    let graph = OpcPackage::from_vec(bytes, opc_source_limits(recorder.options()).ok()?).ok()?;
    let mut package = target.into_opc();
    let mut targets = worksheets(&package)?;
    let mut imported = HashSet::new();
    for (index, host) in hosts.sheets.iter().enumerate() {
        let target = targets.remove(&host.name)?;
        // The local authoring pass emits one worksheet per drawing host.
        let uri = PackURI::new(&format!("/xl/worksheets/sheet{}.xml", index + 1)).ok()?;
        if !host.comments.is_empty() {
            let mut notes = graph
                .get_part(&uri)
                .ok()?
                .rels()
                .iter()
                .filter(|r| r.reltype() == rt::VML_DRAWING);
            let name = notes.next()?.target_partname().ok()?;
            let vml = graph.get_part(&name).ok()?;
            if notes.next().is_some()
                || package.contains_part(&name)
                || vml.rels().iter().next().is_some()
            {
                return None;
            }
            package.try_add_part(vml.clone_part()).ok()?;
            link_sheet(&mut package, &target, &name, true)?;
        }
        if index >= drawings {
            continue;
        }
        let mut rels = graph
            .get_part(&uri)
            .ok()?
            .rels()
            .iter()
            .filter(|r| r.reltype() == rt::DRAWING);
        let drawing = rels.next()?.target_partname().ok()?;
        if rels.next().is_some() || package.contains_part(&drawing) {
            return None;
        }
        let part = graph.get_part(&drawing).ok()?;
        for rel in part.rels().iter() {
            if rel.is_external() || !matches!(rel.reltype(), rt::CHART | rt::IMAGE) {
                return None;
            }
            let key = rel.target_partname().ok()?;
            if !imported.insert(key.clone()) {
                continue;
            }
            let child = graph.get_part(&key).ok()?;
            if package.contains_part(&key) || child.rels().iter().next().is_some() {
                return None;
            }
            package.try_add_part(child.clone_part()).ok()?;
        }
        package.try_add_part(part.clone_part()).ok()?;
        link_sheet(&mut package, &target, &drawing, false)?;
    }
    Package::from_opc(package).ok()
}

//! Copy one worksheet and its privately editable parts into a newly inserted tab.

mod references;

use super::{Edit, Error, Result, State, Workbook, children, excel_name_eq, links};
use crate::cell_values::{drawing_transfer, names, scalar_sst};
use crate::raw::{Records, kind};
use litchi_core::Position;
use litchi_ooxml_common::xml::sheet_name::Rename;
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part};
use references::References;
use std::collections::{BTreeMap, BTreeSet, HashSet};

#[cold]
fn refused(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "copy_sheet",
        reason,
    )
}

impl Edit {
    /// Copy a worksheet within this workbook. Both positions count all tabs in
    /// the staged catalog before insertion, including chart sheets.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid positions, names or unsupported sheet dependencies.
    pub fn copy_sheet(
        &mut self,
        source: Position,
        position: Position,
        name: String,
        state: State,
    ) -> Result<()> {
        self.stage_insertion(Some(source.get()), position, name, state)
    }
}

pub(super) fn populate(
    book: &Workbook,
    package: &mut OpcPackage,
    source: usize,
    position: usize,
    name: &str,
    target: &PackURI,
    index: &PackURI,
) -> Result<()> {
    let sheet = book
        .worksheet_for_catalog_position(source)
        .ok_or_else(|| refused("only worksheets can be copied. Choose a worksheet tab"))?;
    let root = book.worksheet_uri(sheet)?;
    let old = book.package.get_part(&root)?;
    let before = book
        .sheets()
        .nth(source)
        .ok_or(Error::InvalidFormat("missing worksheet"))?
        .name();
    let mut owned = HashSet::new();
    let mut unsupported: Option<PackURI> = None;
    for edge in old.rels().iter() {
        if edge.is_external() || edge.reltype() == crate::binary_index::BINARY_INDEX_RELATIONSHIP {
            continue;
        }
        if edge.reltype() == crate::xml_maps::SINGLE_CELLS_REL
            || !children::collect(&book.package, edge, &mut owned)?
        {
            let uri = edge.target_partname()?;
            if unsupported
                .as_ref()
                .is_none_or(|prev| uri.as_str() < prev.as_str())
            {
                unsupported = Some(uri);
            }
        }
    }
    if let Some(part) = unsupported {
        return Err(Error::GridDependency {
            reason: format!("copy the sheet with {part} in Excel").into_boxed_str(),
            placement: false,
        });
    }

    let limits = book.raw_limits_value();
    let owner = package.main_document_part()?;
    let uri = owner.partname().clone();
    let (xti, updated) = names::worksheet_link(owner.blob(), position, limits)?;
    let mut stream = updated.unwrap_or_else(|| owner.blob().to_vec());
    let refs = References::new(book, source, xti, sheet)?;
    refs.append_names(&mut stream, position)?;
    package.get_part_mut(&uri)?.set_blob(stream);

    let mut mapping = BTreeMap::new();
    let mut reserved = BTreeSet::new();
    for uri in owned {
        let part = book.package.get_part(&uri)?;
        if !part.content_type().starts_with("image/") {
            let dest = drawing_transfer::allocate_graph_uri(&uri, &mut reserved, package)?;
            mapping.insert(uri.as_str().to_owned(), dest);
        }
    }
    let renames = [Rename {
        before,
        after: name,
    }];
    for (partname, dest) in &mapping {
        let uri = PackURI::new(partname.clone())?;
        let original = book.package.get_part(&uri)?;
        let ty = original.content_type();
        let data = original.blob();
        let bytes = if ty == children::TABLE {
            refs.table(original)?
        } else if ty == super::queries::QUERY_TYPE {
            // The copy gets a private query output, still using the workbook
            // connection and the copy's own sheet-local destination name.
            let mut walker = crate::package::walker::RecordWalker::new(data, limits);
            let binding = crate::package::connections::query_binding(&mut walker);
            if !binding.is_ok_and(|(id, output)| {
                book.connections().and_then(|c| c.by_id(id)).is_some()
                    && book
                        .formula_context
                        .name_bindings
                        .lookup(
                            &output,
                            litchi_sheet::names::NameScope::Sheet(source),
                            false,
                        )
                        .is_some()
            }) {
                return Err(Error::GridDependency {
                    reason: format!("check the connection and output range of {uri} in Excel before copying the sheet").into_boxed_str(),
                    placement: false,
                });
            }
            let mut output = data.to_vec();
            let mut records = Records::new(&data[..walker.offset()], limits);
            while let Some(record) = records.next() {
                let r = record?;
                if r.kind() == kind::REVISION_PTR && r.len() == 16 {
                    new_uid(
                        &mut output[records.offset() - r.len()..records.offset()],
                        dest,
                    );
                }
            }
            output
        } else if ty.ends_with("+xml") || ty == litchi_opc::constants::content_type::OFC_VML_DRAWING
        {
            links::rename(&uri, data, &renames)?.unwrap_or_else(|| data.to_vec())
        } else {
            data.to_vec()
        };
        let mut copied = BlobPart::new(dest.clone(), ty.to_owned(), bytes);
        relationships(&book.package, original, &mut copied, &mapping)?;
        package.try_add_part(Box::new(copied))?;
    }
    let mut bytes =
        super::rewrite_sheet_view_flags(old.blob(), super::Kind::Worksheet, false, limits)?
            .unwrap_or_else(|| old.blob().to_vec());
    let mut strings = 0u32;
    let mut records = Records::new(old.blob(), limits);
    while let Some(r) = records.next() {
        let r = r?;
        let payload = &mut bytes[records.offset() - r.len()..records.offset()];
        match r.kind() {
            kind::WS_PROP if payload.len() > 23 => {
                return Err(refused(
                    "copy the worksheet with its VBA code name in Excel",
                ));
            },
            kind::CELL_ISST => {
                strings = strings
                    .checked_add(1)
                    .ok_or_else(|| refused("too many shared strings"))?
            },
            kind::REVISION_PTR if r.len() == 16 => new_uid(payload, target),
            _ => refs.rebind(r.kind(), payload)?,
        }
    }
    let binary = crate::binary_index::encode_for_worksheet(
        &bytes,
        crate::binary_index::Limits::publication_default(),
    )?;
    package.get_part_mut(index)?.set_blob(binary);
    let new = package.get_part_mut(target)?;
    new.set_blob(bytes);
    // Source relationship IDs are embedded in the worksheet records. Give
    // the newly generated binary index an unused ID after copying them.
    *new.rels_mut() = litchi_opc::Relationships::new(target.base_uri().to_owned());
    relationships(&book.package, old, new, &mapping)?;
    new.relate_to(
        &index.relative_ref(target.base_uri()),
        crate::binary_index::BINARY_INDEX_RELATIONSHIP,
    );
    if strings != 0 {
        scalar_sst::add_references(package, strings, limits)?;
    }
    Ok(())
}

fn relationships(
    package: &OpcPackage,
    original: &dyn Part,
    copy: &mut dyn Part,
    mapping: &BTreeMap<String, PackURI>,
) -> Result<()> {
    for edge in original.rels().iter() {
        if edge.reltype() == crate::binary_index::BINARY_INDEX_RELATIONSHIP {
            continue;
        }
        let target = if edge.is_external() {
            edge.target_ref().to_owned()
        } else {
            // OPC relationship targets can differ from their parts in ASCII case.
            let uri = super::canonical_sheet_removal_target(package, edge)?;
            mapping
                .get(uri.as_str())
                .unwrap_or(&uri)
                .relative_ref(copy.partname().base_uri())
        };
        copy.rels_mut().try_add_relationship(
            edge.reltype().to_owned(),
            target,
            edge.r_id().to_owned(),
            edge.target_mode(),
        )?;
    }
    Ok(())
}

// BrtUid is optional. Derive a fresh value from the allocated destination
// and the source UID so replay of the same patch reproduces the same bytes.
fn new_uid(bytes: &mut [u8], target: &PackURI) {
    use sha2::{Digest, Sha256};
    let mut hash = Sha256::new();
    hash.update(target.as_str().as_bytes());
    hash.update(&*bytes);
    bytes.copy_from_slice(&hash.finalize()[..16]);
}

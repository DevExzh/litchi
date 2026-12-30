//! Parts owned by a removed sheet and Excel layout records on surviving sheets.

use super::{HashSet, PackURI, Records, Result, canonical_sheet_removal_target, kind};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, Relationship};

/// Follow only known edges. The caller checks all incoming relationships
/// against the complete set before publishing any deletion.
pub(super) fn collect(
    package: &OpcPackage,
    link: &Relationship,
    removed: &mut HashSet<PackURI>,
) -> Result<bool> {
    let target = canonical_sheet_removal_target(package, link)?;
    let part = package.get_part(&target)?;
    let expected = match link.reltype() {
        rt::COMMENTS | rt::STRICT_COMMENTS => "application/vnd.ms-excel.comments",
        rt::VML_DRAWING => ct::OFC_VML_DRAWING,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"
        | "http://purl.oclc.org/ooxml/officeDocument/relationships/printerSettings" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
        },
        rt::DRAWING | rt::STRICT_DRAWING => ct::OFC_DRAWING,
        _ => return Ok(false),
    };
    // An empty, relationship-free drawing is also safe to discard when
    // a producer assigned it a generic content type.
    if part.content_type() != expected
        && !(link.reltype() == rt::DRAWING
            && part.rels().is_empty()
            && litchi_spreadsheet_drawing::objects::is_empty(part.blob()))
    {
        return Ok(false);
    }
    for edge in part.rels().iter().filter(|edge| !edge.is_external()) {
        let uri = canonical_sheet_removal_target(package, edge)?;
        let child = package.get_part(&uri)?;
        let known = match (expected, edge.reltype()) {
            (ct::OFC_DRAWING, rt::CHART | rt::STRICT_CHART) => {
                child.content_type() == ct::DML_CHART
            },
            (ct::OFC_DRAWING | ct::OFC_VML_DRAWING, rt::IMAGE | rt::STRICT_IMAGE) => {
                child.content_type().starts_with("image/")
            },
            _ => false,
        };
        if !known || !child.rels().is_empty() {
            return Ok(false);
        }
        removed.insert(uri);
    }
    removed.insert(target);
    Ok(true)
}

/// Excel wraps row metrics and worksheet identifiers in alternate content.
/// The 16-byte BrtUid shares its record number with a workbook revision pointer.
pub(super) fn layout(records: &mut Records<'_>) -> Result<bool> {
    const WS_FMT_INFO_EX14: u16 = 0x0415;
    let Some(record) = records.next().transpose()? else {
        return Ok(false);
    };
    let known = match record.kind() {
        kind::REVISION_PTR => record.len() == 16,
        k if k == kind::RW_DESCENT || k.get() == WS_FMT_INFO_EX14 => record.len() == 2,
        _ => false,
    };
    Ok(known
        && records
            .next()
            .transpose()?
            .is_some_and(|end| end.kind() == kind::AC_END && end.payload().is_empty()))
}

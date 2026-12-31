//! Parts owned by a removed sheet and Excel layout records on surviving sheets.

use super::{
    Error, HashSet, PackURI, Records, Result, Workbook, canonical_sheet_removal_target, kind,
};
use crate::package::connections::{self, ParameterType, ParameterValue};
use litchi_core::sheet::traits::WorkbookTrait as _;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, Relationship};
use std::borrow::Cow;

const TABLE: &str = "application/vnd.ms-excel.table";
const QUERY: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable";
const STRICT_QUERY: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/queryTable";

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
        rt::TABLE | rt::STRICT_TABLE => TABLE,
        QUERY | STRICT_QUERY => {
            return Err(unsupported(
                "a standalone query may own a connection. Delete the query in Excel before removing its sheet",
            ));
        },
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
            // A ListObject owns its query part. A query linked directly
            // from a worksheet can also require deleting a connection.
            (TABLE, QUERY | STRICT_QUERY) => {
                child.content_type() == "application/vnd.ms-excel.queryTable"
            },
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

/// Extended rules use the workbook's existing XTI and name tables, just
/// like classic rules. Only consume known rule containers and their styles.
pub(super) fn rule_extension(
    records: &mut Records<'_>,
    limits: crate::raw::Limits,
    names: &mut crate::cell_values::names::Scoped<'_>,
    dropped_tables: &HashSet<u32>,
) -> Result<bool> {
    let mut rule = false;
    while let Some(item) = records.next() {
        let record = item?;
        match record.kind() {
            kind::FRT_END => return Ok(rule && record.payload().is_empty()),
            kind::AC_BEGIN if layout(records)? => {},
            kind::BEGIN_D_VALS14
            | kind::END_D_VALS14
            | kind::BEGIN_COND_FORMATTINGS
            | kind::END_COND_FORMATTINGS
            | kind::BEGIN_COND_FORMATTING14
            | kind::END_COND_FORMATTING14
            | kind::END_CF_RULE14
            | kind::BEGIN_DXFS
            | kind::DXF
            | kind::END_DXFS => {},
            kind::D_VAL14 | kind::BEGIN_CF_RULE14 => {
                names.retain_rule(record.kind(), record.payload(), limits, dropped_tables)?;
                rule = true;
            },
            _ => return Ok(false),
        }
    }
    Ok(false)
}

/// Excel keeps workbook connections after dropping a query-backed table.
/// A parameter formula or a surviving calculated column can still use a
/// deleted sheet or name.
pub(super) fn check_sources(
    book: &Workbook,
    removed: &HashSet<PackURI>,
    tabs: &[bool],
) -> Result<HashSet<u32>> {
    let mut tables = HashSet::new();
    for table in book.tables() {
        if *tabs.get(table.sheet_index()).ok_or(Error::InvalidFormat(
            "table sheet index exceeds the sheet catalog",
        ))? {
            tables.insert(table.table_id());
        }
    }
    let mut blocked = FormulaDependency::default();
    for part in book.package.iter_parts() {
        let ty = part.content_type();
        if ty.eq_ignore_ascii_case(crate::workbook::pivots::CACHE_TYPE) {
            return Err(unsupported(
                "a pivot cache may use this sheet. Change its source in Excel before deleting the sheet",
            ));
        }
        if ty.eq_ignore_ascii_case(connections::package::CONNECTIONS_CONTENT_TYPE) {
            check_connections(book, part.partname())?;
        }
        if !ty.eq_ignore_ascii_case(TABLE) || removed.contains(part.partname()) {
            continue;
        }
        for item in Records::new(
            book.package.get_part(part.partname())?.blob(),
            book.raw_limits_value(),
        ) {
            let what = match item?.kind() {
                kind::LIST_CC_FMLA => "calculated column",
                kind::LIST_TR_FMLA => "table totals formula",
                kind::FRT_BEGIN => "table extension",
                _ => continue,
            };
            blocked.record(part.partname(), what);
            break;
        }
    }
    blocked.check(book, true)?;
    Ok(tables)
}

/// Several surviving parts may block the edit. Select the first by URI
/// so the diagnostic is stable across package map iteration orders.
#[derive(Default)]
pub(super) struct FormulaDependency<'a>(Option<(&'a PackURI, &'static str)>);

impl<'a> FormulaDependency<'a> {
    pub(super) fn record(&mut self, uri: &'a PackURI, what: &'static str) {
        if self
            .0
            .is_none_or(|(prior, _)| uri.as_str() < prior.as_str())
        {
            self.0 = Some((uri, what));
        }
    }

    pub(super) fn check(self, book: &Workbook, table: bool) -> Result<()> {
        if let Some((part, what)) = self.0 {
            return Err(dependency(book, part, what, table));
        }
        Ok(())
    }
}

// Resolve the catalog position only on refusal. A chart tab counts in
// the public path, and a worksheet part number need not match its tab.
#[cold]
fn dependency(book: &Workbook, part: &PackURI, what: &str, table: bool) -> Error {
    for sheet in 0..book.worksheet_count() {
        let Ok(uri) = book.worksheet_uri(sheet) else {
            continue;
        };
        let owns = if table {
            book.package.get_part(&uri).is_ok_and(|p| {
                p.rels().iter().any(|rel| {
                    !rel.is_external()
                        && matches!(rel.reltype(), rt::TABLE | rt::STRICT_TABLE)
                        && rel.target_partname().as_ref().ok() == Some(part)
                })
            })
        } else {
            &uri == part
        };
        if owns && let Ok(tab) = book.catalog_position_for_worksheet(sheet) {
            return Error::GridDependency {
                reason: format!("the {what} on /sheet[{}] may use the selected sheet. Check it in Excel before deleting the sheet",tab + 1).into_boxed_str(),
                placement: false,
            };
        }
    }
    unsupported(
        "a worksheet formula or extension may use the selected sheet. Check it in Excel before deleting the sheet",
    )
}

fn check_connections(book: &Workbook, uri: &PackURI) -> Result<()> {
    let sources = book.connections().ok_or_else(|| unsupported(
        "the workbook cannot resolve its connections. Repair them in Excel before deleting the sheet",
    ))?;
    for parameter in sources
        .connections
        .iter()
        .flat_map(|source| &source.parameters)
    {
        if !matches!(
            parameter.parameter_type,
            ParameterType::Prompt | ParameterType::Value
        ) || matches!(parameter.value, Some(ParameterValue::CellFormula(_)))
        {
            return Err(unsupported(
                "a connection parameter may read this sheet. Change its source in Excel before deleting the sheet",
            ));
        }
    }
    let mut records = Records::new(book.package.get_part(uri)?.blob(), book.raw_limits_value());
    while let Some(item) = records.next() {
        let kind = item?.kind();
        if kind == kind::AC_BEGIN && layout(&mut records)? {
            continue;
        }
        if !connections::codec::is_modeled_record(kind) {
            return Err(unsupported(
                "a connection extension may use this sheet. Check the connection in Excel before deleting the sheet",
            ));
        }
    }
    Ok(())
}

fn unsupported(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "remove_sheet",
        reason,
    )
}

pub(super) fn check_xml<'a>(
    book: &Workbook,
    tables: &HashSet<u32>,
    content_type: &str,
    bytes: &'a [u8],
) -> Result<Cow<'a, [u8]>> {
    let xml = xml_for_scan(bytes)?;
    if !tables.is_empty()
        && ["chart", "drawing", "controlproperties"]
            .iter()
            .any(|kind| content_type.contains(kind))
        && xml.contains(&b'[')
        && book.tables().iter().any(|table| {
            tables.contains(&table.table_id())
                && crate::sheet::settings::names_table(&xml, table.display_name())
        })
    {
        return Err(unsupported(
            "an XML part refers to a column of the table. Redirect the reference before deleting the sheet",
        ));
    }
    Ok(xml)
}

/// Excel can store a Power Query DataMashup as UTF-16 custom XML. Only
/// the dependency scan needs UTF-8. The package keeps the original bytes.
fn xml_for_scan(data: &[u8]) -> Result<Cow<'_, [u8]>> {
    let units = match data {
        [0xff, 0xfe, rest @ ..] | [0xfe, 0xff, rest @ ..] => rest,
        _ => return Ok(Cow::Borrowed(data)),
    };
    let (pairs, tail) = units.as_chunks::<2>();
    if !tail.is_empty() {
        return Err(Error::Encoding("truncated UTF-16 XML"));
    }
    let mut text = String::new();
    text.try_reserve_exact(pairs.len().saturating_mul(3))
        .map_err(|source| Error::Allocation {
            resource: "XLSB sheet reference XML",
            source,
        })?;
    let words = pairs.iter().map(|&bytes| {
        if data[0] == 0xff {
            u16::from_le_bytes(bytes)
        } else {
            u16::from_be_bytes(bytes)
        }
    });
    for ch in char::decode_utf16(words) {
        text.push(ch.map_err(|_error| Error::Encoding("invalid UTF-16 XML"))?);
    }
    Ok(Cow::Owned(text.into_bytes()))
}

//! Parts owned by a removed sheet and Excel layout records on surviving sheets.

use super::{
    Error, HashSet, PackURI, Records, Result, Workbook, canonical_sheet_removal_target, kind,
};
use crate::package::connections::{self, ParameterType, ParameterValue};
use litchi_drawingml::chart::chartex;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, Relationship};
use std::borrow::Cow;

pub(super) const TABLE: &str = "application/vnd.ms-excel.table";
pub(super) const QUERY: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable";
pub(super) const STRICT_QUERY: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/queryTable";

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
        QUERY | STRICT_QUERY => super::queries::QUERY_TYPE,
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
            (TABLE, QUERY | STRICT_QUERY) => child.content_type() == super::queries::QUERY_TYPE,
            (ct::OFC_DRAWING, rt::CHART | rt::STRICT_CHART) => {
                child.content_type() == ct::DML_CHART
            },
            (ct::OFC_DRAWING | ct::OFC_VML_DRAWING, rt::IMAGE | rt::STRICT_IMAGE) => {
                child.content_type().starts_with("image/")
            },
            _ => false,
        };
        if !known {
            return Ok(false);
        }
        for companion in child.rels().iter() {
            if child.content_type() != ct::DML_CHART || companion.is_external() {
                return Ok(false);
            }
            let ty = match companion.reltype() {
                chartex::STYLE_RELATIONSHIP_TYPE => chartex::STYLE_CONTENT_TYPE,
                chartex::COLORS_RELATIONSHIP_TYPE => chartex::COLORS_CONTENT_TYPE,
                _ => return Ok(false),
            };
            let name = canonical_sheet_removal_target(package, companion)?;
            let style = package.get_part(&name)?;
            if !style.content_type().eq_ignore_ascii_case(ty) || !style.rels().is_empty() {
                return Ok(false);
            }
            removed.insert(name);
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

/// Excel keeps workbook connections after dropping a query-backed table.
/// A parameter formula or a surviving calculated column can still use a
/// deleted sheet or name.
pub(super) fn check_sources(
    book: &Workbook,
    removed: &HashSet<PackURI>,
    tabs: &[bool],
    names: &mut crate::cell_values::names::Scoped,
) -> Result<HashSet<u32>> {
    let mut tables = HashSet::new();
    for table in book.tables() {
        if *tabs.get(table.sheet_index()).ok_or(Error::InvalidFormat(
            "table sheet index exceeds the sheet catalog",
        ))? {
            tables.insert(table.table_id());
        }
    }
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
            let item = item?;
            if item.kind() == kind::FRT_BEGIN {
                return Err(unsupported(
                    "a table extension may use this sheet. Check the table in Excel before deleting the sheet",
                ));
            }
            if matches!(item.kind(), kind::LIST_CC_FMLA | kind::LIST_TR_FMLA) {
                // The column template can outlive every formula cell in it.
                // Its 3-D operands share the workbook's sheet index just as
                // cell formulas do, but its name operands need their own edit.
                let payload = item.payload();
                let limits = book.raw_limits_value();
                for [body, extra] in crate::sheet::settings::formulas(item.kind(), payload, limits)?
                {
                    let tokens = super::Parser::with_base_cell_and_extra(
                        &payload[body],
                        &payload[extra],
                        0,
                        0,
                        limits,
                    )
                    .parse()
                    .map_err(|_error| {
                        unsupported("a table formula cannot be read. Remove the sheet in Excel")
                    })?;
                    names.retain_references(&tokens);
                    if tokens.iter().any(|token| {
                        matches!(token, super::Token::TableReference(r)
                        if r.list_index.is_some_and(|id| tables.contains(&id)))
                    }) {
                        return Err(unsupported(
                            "a table formula uses a column on this sheet. Redirect the formula in Excel before deleting the sheet",
                        ));
                    }
                    super::check_formula_targets(tokens, tabs, &book.formula_context, None)
                        .map_err(|error| {
                            if matches!(error, Error::InvalidFormula(_)) {
                                unsupported("a table formula has an unresolved sheet reference. Remove the sheet in Excel")
                            } else {
                                error
                            }
                        })?;
                }
            }
        }
    }
    Ok(tables)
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

pub(super) fn unsupported(reason: &'static str) -> Error {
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

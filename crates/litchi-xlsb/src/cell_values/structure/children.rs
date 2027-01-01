//! Parts owned by a removed sheet and Excel layout records on surviving sheets.

use super::{
    Error, HashSet, PackURI, Records, Result, Workbook, canonical_sheet_removal_target, kind,
};
use crate::package::connections::{self, ParameterType, ParameterValue};
use litchi_core::sheet::traits::WorkbookTrait as _;
use litchi_drawingml::chart::chartex;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, Relationship};
use std::borrow::Cow;

pub(super) const TABLE: &str = "application/vnd.ms-excel.table";
pub(super) const PRINTER_SETTINGS: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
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
            PRINTER_SETTINGS
        },
        rt::DRAWING | rt::STRICT_DRAWING => ct::OFC_DRAWING,
        rt::TABLE | rt::STRICT_TABLE => TABLE,
        crate::xml_maps::SINGLE_CELLS_REL => crate::xml_maps::SINGLE_CELLS_CONTENT_TYPE,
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

/// A parameter formula or a surviving calculated column can still use a
/// deleted sheet or name.
pub(super) fn check_sources(
    book: &Workbook,
    removed: &HashSet<PackURI>,
    tabs: &[bool],
    names: &mut crate::cell_values::names::Scoped<'_>,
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
            let item = item?;
            if item.kind() == kind::FRT_BEGIN {
                blocked.record(part.partname(), "table extension");
                break;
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
                    super::check_formula_targets(tokens, tabs, &tables, &book.formula_context, None)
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
    blocked.check(book, true)?;
    Ok(tables)
}

/// Only surviving formulas can refer to a discarded table. Work on the
/// final parts so changes to sheet views and local names are retained.
pub(super) fn invalidate_tables(
    package: &mut OpcPackage,
    workbook: &PackURI,
    ids: &HashSet<u32>,
    limits: crate::raw::Limits,
) -> Result<bool> {
    let mut edits = Vec::new();
    for part in package.iter_parts() {
        if part.partname() != workbook
            && !part
                .content_type()
                .eq_ignore_ascii_case(super::WORKSHEET_CONTENT_TYPE)
            && !part.content_type().eq_ignore_ascii_case(TABLE)
        {
            continue;
        }
        let data = package.get_part(part.partname())?.blob();
        if memchr::memmem::find(data, &[0x18, 0x19]).is_some()
            && let Some(output) = crate::sheet::settings::invalidate_tables(data, ids, limits)?
        {
            edits.push((part.partname().clone(), output));
        }
    }
    if edits.is_empty() {
        return Ok(false);
    }
    package.replace_part_payloads(edits)?;
    Ok(true)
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

/// Excel keeps the original parameter formula and marks both endpoints
/// of its local link as deleted. Further tab removals keep that slot.
fn parameter_target(book: &Workbook, index: u16) -> bool {
    let context = &book.formula_context;
    context.is_internal_single_sheet_xti(index)
        || context
            .external_sheets
            .get(usize::from(index))
            .is_some_and(|xti| {
                (xti.first_sheet, xti.last_sheet) == (-1, -1)
                    && matches!(
                        context.supporting_links.get(xti.external_link as usize),
                        Some(crate::package::formula::SupportingLink::SelfWorkbook)
                    )
            })
}

#[cold]
pub(super) fn parameter_error(
    connection: &connections::Connection,
    parameter: &connections::Parameter,
    reason: &str,
) -> Error {
    Error::GridDependency {
        reason: format!(
            "connection parameter {:?} in {:?} {reason}",
            parameter.name, connection.name
        )
        .into_boxed_str(),
        placement: false,
    }
}

fn check_connections(book: &Workbook, uri: &PackURI) -> Result<()> {
    let sources = book.connections().ok_or_else(|| unsupported(
        "the workbook cannot resolve its connections. Repair them in Excel before deleting the sheet",
    ))?;
    for (source, parameter) in sources
        .connections
        .iter()
        .flat_map(|source| source.parameters.iter().map(move |p| (source, p)))
    {
        // Excel stores a cell parameter as a single absolute PtgRef3d
        // with an empty ancillary stream. BrtExternSheet keeps its slot
        // even when its target becomes the deleted-sheet marker.
        if parameter.parameter_type == ParameterType::CellReference
            && let Some(ParameterValue::CellFormula(bytes)) = &parameter.value
            && bytes.len() == 17
            && let Ok((formula, 17)) =
                crate::formula::FormulaStreams::parse(bytes, book.raw_limits_value())
            && let (tokens, []) = formula.parts()
            && let Ok(
                [
                    super::Token::CellRef3d {
                        sheet_index,
                        row_relative: false,
                        col_relative: false,
                        ..
                    },
                ],
            ) = super::Parser::new(tokens, book.raw_limits_value())
                .parse()
                .as_deref()
            && parameter_target(book, *sheet_index)
        {
            continue;
        }
        if !matches!(
            parameter.parameter_type,
            ParameterType::Prompt | ParameterType::Value
        ) || matches!(parameter.value, Some(ParameterValue::CellFormula(_)))
        {
            return Err(parameter_error(
                source,
                parameter,
                "may read this sheet. Change its source in Excel before deleting the sheet",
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

#[cold]
#[inline(never)]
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
    let xml = crate::package::utils::xml_for_scan(bytes)?;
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

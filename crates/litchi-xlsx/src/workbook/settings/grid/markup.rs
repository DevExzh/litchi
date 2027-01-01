//! Reference-free producer metadata and the two rule extensions that the
//! grid scanner can process with their base SpreadsheetML counterparts.

use super::guard::{REVISION, X14, X15};
use super::{GridResult, Shift, unsupported};
use crate::workbook::model::SheetData;
use litchi_sheet::formula::{Expr, SheetScope, Target, text};
use litchi_spreadsheet_drawing::grid;
use std::sync::Arc;

pub(super) struct Context<'a> {
    pub order: Option<super::order::Order>,
    pub book: &'a crate::workbook::Workbook,
    pub index: usize,
    pub catalog: Vec<&'a str>,
}

const XM: &[u8] = b"http://schemas.microsoft.com/office/excel/2006/main";

pub(super) fn extension(uri: &[u8], name: &[u8], workbook: bool, empty: bool) -> GridResult<()> {
    const MAC: &[u8] = b"http://schemas.microsoft.com/office/mac/excel/2008/main";
    const CALC: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
    const COMPAT: &[u8] =
        b"http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
    const RULES: &[u8] = b"conditionalFormattings conditionalFormatting cfRule cfvo dataBar \
        iconSet colorScale color fillColor borderColor negativeFillColor negativeBorderColor \
        axisColor cfIcon dataValidations dataValidation formula1 formula2 id dxf";
    let names: &[u8] = match workbook {
        true if empty && uri == REVISION => b"revisionPtr",
        true if empty && (uri == X15 || uri == X14) => b"workbookPr",
        true if uri == CALC => b"calcFeatures feature",
        true if uri == COMPAT => b"version",
        true if uri == b"http://schemas.libreoffice.org/" => b"extCalcPr",
        true if empty && uri == MAC => b"ArchID",
        false if empty && uri == MAC => b"PLV",
        false if uri == XM => b"f sqref",
        false if uri == X14 => RULES,
        _ => b"",
    };
    if names.split(|&b| b == b' ').any(|token| token == name) {
        return Ok(());
    }
    Err("unsupported extension or alternate markup")
}

#[inline(never)]
pub(super) fn check_parts(
    opc: &litchi_opc::OpcPackage,
    sheets: &[Arc<SheetData>],
    sheet: usize,
    shift: Shift<'_>,
    local: &std::collections::HashMap<String, bool>,
    object_drawing: Option<&litchi_opc::PackURI>,
    mut controls: Option<(&mut super::Staged, bool)>,
) -> crate::Result<bool> {
    let mut changed = false;
    let name = sheets.get(sheet).map_or("", |sheet| sheet.name.as_str());
    let moves = |area| shift.moves(area);
    let mut ownership = None;
    for part in opc.iter_parts() {
        let ty = part.content_type();
        if shift.band.is_some() {
            use litchi_opc::constants::content_type as ct;
            match ty {
                ct::SML_PIVOT_CACHE_DEFINITION => {
                    shift
                        .pivot_source(opc.get_part(part.partname())?.blob())
                        .map_err(|e| shift.dependency(part.partname(), e))?;
                    continue;
                },
                ct::SML_PIVOT_TABLE | ct::SML_PIVOT_CACHE_RECORDS => continue,
                // The containing table owns the result range. The query
                // definition has connection and column IDs only.
                crate::QUERY_TABLE_CONTENT_TYPE => continue,
                _ => {},
            }
        }
        let drawing = grid::is_drawing(ty, part.partname().as_str());
        let vml = ty == litchi_opc::constants::content_type::OFC_VML_DRAWING
            || part.partname().as_str().ends_with(".vml");
        // Only form controls own editable VML links. Other VML parts
        // still take the existing read-only drawing dependency path.
        let control = ty == crate::form_control::CONTROL_PROPERTIES_CONTENT_TYPE
            || vml
                && (controls.as_ref().is_some_and(|(_, local_controls)| {
                    *local_controls
                        && local.contains_key(&part.partname().as_str().to_ascii_lowercase())
                }) || super::embedded::legacy_control(opc.get_part(part.partname())?.blob()));
        let checked = control && controls.is_some()
            || shift.is_cut() && (drawing || ty == "application/vnd.ms-office.chartex+xml");
        if shift.is_cut()
            && matches!(
                ty,
                litchi_opc::constants::content_type::DML_CHART
                    | "application/vnd.ms-office.chartstyle+xml"
                    | "application/vnd.ms-office.chartcolorstyle+xml"
            )
        {
            continue;
        }
        if checked {
            let bytes = opc.get_part(part.partname())?.blob();
            // Some VML contains HTML line breaks. A part without link
            // fields has no formula dependency to decode.
            static LINKS: &[&[u8]] = &[
                b"Fmla",
                b"fmla",
                b"linkedCell",
                b"listFillRange",
                b"textlink",
                b"macro",
                b"href",
            ];
            if !vml
                || LINKS
                    .iter()
                    .any(|key| memchr::memmem::find(bytes, key).is_some())
            {
                let owner = (!ty.contains("chart"))
                    .then(|| local.contains_key(&part.partname().as_str().to_ascii_lowercase()));
                let stationary = owner == Some(true)
                    && object_drawing != Some(part.partname())
                    && super::links::alternate(bytes);
                if control && let Some((staged, _)) = &mut controls {
                    let mut edits = super::body::Edits::default();
                    let linked =
                        shift.control_links(bytes, name, owner == Some(true), &mut edits, 0);
                    linked.map_err(|_| crate::Error::GridDependency {
                        part: part.partname().to_string(),
                        reason: "cannot shift a form control link. Check its formula in Excel first",
                    })?;
                    if !edits.0.is_empty() {
                        // A link on another tab follows its explicit target.
                        // The drawing and any unqualified links stay local.
                        if owner == Some(false) {
                            if ownership.is_none() {
                                ownership =
                                    Some(opc.inbound_index(litchi_opc::BrokenTarget::Report)?);
                            }
                            if ownership
                                .as_ref()
                                .and_then(|index| index.count(part.partname()))
                                != Some(1)
                            {
                                return Err(crate::Error::GridDependency {
                                    part: part.partname().to_string(),
                                    reason: "shared control link. Separate the controls in Excel first",
                                });
                            }
                        }
                        changed |=
                            staged.replace_blob(part.partname(), super::splice(bytes, edits.0)?)?;
                    }
                } else {
                    shift
                        .check_links(bytes, name, owner, stationary)
                        .map_err(|_| {
                            shift.dependency(
                                part.partname(),
                                unsupported(if ty.contains("chart") {
                                    "chart reference"
                                } else {
                                    "drawing or control formula"
                                }),
                            )
                        })?;
                }
            }
        }
        static BLOCKED: [(&str, &str); 6] = [
            ("pivot", "pivot source"),
            ("chart", "chart reference"),
            ("queryTable", "query table"),
            ("revision", crate::error::TRACKED_WORKBOOK),
            ("volatileDependencies", "volatile cell"),
            ("controlproperties", "control property"),
        ];
        for (kind, reason) in &BLOCKED {
            if !checked && ty.contains(kind) {
                return Err(unsupported(reason));
            }
        }
        if ty == litchi_opc::constants::content_type::SML_TABLE && shift.band.is_none() {
            check_table(opc.get_part(part.partname())?.blob(), sheets, sheet)?;
        }
        // Inspect linked drawings on unedited sheets too. A shape or form
        // control can refer to cells on any worksheet.
        if drawing && !checked {
            grid::drawing(opc.get_part(part.partname())?.blob(), false, name, &moves)
                .map_err(unsupported)?;
        }
        if let Some(link) = grid::moved_link(part.rels(), name, &moves) {
            return Err(crate::Error::InternalLink {
                part: part.partname().to_string(),
                target: link.to_owned(),
            });
        }
    }
    Ok(changed)
}

// The selected sheet's own table relationships were checked separately.
// On another sheet only an explicit reference can address the edited grid.
fn check_table(bytes: &[u8], sheets: &[Arc<SheetData>], sheet: usize) -> crate::Result<()> {
    if !bytes.contains(&b'!') && !bytes.contains(&b'&') {
        return Ok(());
    }
    let unreadable = || unsupported("cannot check worksheet table formulas");
    let table = crate::parse_table_xml(bytes)
        .map_err(|_| unreadable())?
        .ok_or_else(unreadable)?;
    for column in &table.columns {
        for formula in [
            &column.calculated_column_formula,
            &column.totals_row_formula,
        ]
        .into_iter()
        .flatten()
        {
            if !formula.text.contains('!') {
                continue;
            }
            let expr = text::parse(&formula.text).map_err(|_| unreadable())?;
            let mut linked = false;
            expr.walk(&mut |e| {
                if !linked
                    && let Expr::Reference(r) = e
                    && !matches!(r.target, Target::Error)
                {
                    linked = references_sheet(&r.scope, sheets, sheet);
                }
            });
            if linked {
                return Err(crate::Error::TableFormulaReference(format!(
                    "table {:?}, column {:?}",
                    table.display_name, column.name
                )));
            }
        }
    }
    Ok(())
}

pub(super) fn references_sheet(
    scope: &SheetScope,
    sheets: &[Arc<SheetData>],
    sheet: usize,
) -> bool {
    let (first, last) = match scope {
        SheetScope::Sheet(name) => (name, None),
        SheetScope::Span(a, b) => (a, Some(b)),
        SheetScope::External {
            book: 0,
            first: Some(name),
            last,
        } => (name, last.as_ref()),
        _ => return false,
    };
    let Some(last) = last else {
        return crate::sheet::equivalent(&sheets[sheet].name, first);
    };
    let index = |name: &str| {
        sheets
            .iter()
            .position(|s| crate::sheet::equivalent(&s.name, name))
    };
    index(first)
        .zip(index(last))
        .is_some_and(|(a, b)| (a.min(b)..=a.max(b)).contains(&sheet))
}

// Relationship lists and data model identifiers have no grid coordinates.
// Their drawing anchors and pivot sources are checked at the owning parts.
pub(super) fn identifiers(uri: &str, book: bool) -> bool {
    static BOOK: &[&str] = &[
        "{BBE1A952-AA13-448E-AADC-164F8A28A991}",
        "{46BE6895-7355-4A93-B00E-2C351335B9C9}",
        crate::timelines::TIMELINE_CACHE_EXTENSION_URI,
        crate::workbook::data_model::DATA_MODEL_EXTENSION_URI,
        "{841E416B-1EF1-43B6-AB56-02D37102CBD5}",
        "{983426D0-5260-488C-9760-48F4B6AC55F4}",
    ];
    static SHEET: &[&str] = &[
        "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}",
        crate::timelines::TIMELINES_EXTENSION_URI,
    ];
    (if book { BOOK } else { SHEET })
        .iter()
        .any(|id| uri.eq_ignore_ascii_case(id))
}

pub(super) fn uri(value: &str, book: bool) -> GridResult<()> {
    if value == "http://schemas.microsoft.com/office/mac/excel/2008/main" {
        return Ok(());
    }
    let known: &[[u8; 38]] = if book {
        &[
            *b"{7523E5D3-25F3-A5E0-1632-64F254C22452}",
            *b"{79F54976-1DA5-4618-B147-4CDE4B953A38}",
            *b"{140A7094-0E35-4892-8432-C4D2E57EDEB5}",
            *b"{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
            *b"{7626C862-2A13-11E5-B345-FEFF819CDC9F}",
            *b"{D14903EA-33C4-47F7-8F05-3474C54BE107}",
        ]
    } else {
        &[
            *b"{64002731-A6B0-56B0-2670-7721B7C09600}",
            *b"{78C0D931-6437-407d-A8EE-F0AAD7539E65}",
            *b"{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}",
            *b"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}",
        ]
    };
    if known
        .iter()
        .any(|s| value.as_bytes().eq_ignore_ascii_case(s))
    {
        Ok(())
    } else {
        Err("unsupported workbook or worksheet extension")
    }
}

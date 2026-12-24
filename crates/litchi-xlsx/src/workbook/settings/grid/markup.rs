//! Reference-free producer metadata and the two rule extensions that the
//! grid scanner can process with their base SpreadsheetML counterparts.

use super::guard::{REVISION, X14, X15};
use super::{GridResult, unsupported};
use crate::workbook::model::SheetData;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_sheet::formula::{Expr, SheetScope, Target, text};
use quick_xml::events::Event;
use std::sync::Arc;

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

pub(super) fn check_parts(
    opc: &litchi_opc::OpcPackage,
    sheets: &[Arc<SheetData>],
    sheet: usize,
) -> crate::Result<()> {
    for part in opc.iter_parts() {
        let ty = part.content_type();
        static BLOCKED: [(&str, &str); 6] = [
            ("pivot", "pivot source"),
            ("chart", "chart reference"),
            ("queryTable", "query table"),
            ("revision", "revision history"),
            ("volatileDependencies", "volatile cell"),
            ("controlproperties", "control property"),
        ];
        for (kind, reason) in &BLOCKED {
            if ty.contains(kind) {
                return Err(unsupported(reason));
            }
        }
        if ty == litchi_opc::constants::content_type::SML_TABLE {
            check_table(opc.get_part(part.partname())?.blob(), sheets, sheet)?;
        }
        // Inspect linked drawings on unedited sheets too. A shape or form
        // control can refer to cells on any worksheet.
        if ty.contains("drawing")
            || ty.contains("vmlDrawing")
            || part.partname().as_str().ends_with(".vml")
            || part.partname().as_str().contains("/drawings/")
        {
            drawing(opc.get_part(part.partname())?.blob(), false).map_err(unsupported)?;
        }
    }
    Ok(())
}

// Even an empty worksheet can have a drawing part. Only anchors need
// moving. Ordinary shapes often carry empty macro and textlink attributes.
pub(super) fn drawing(bytes: &[u8], local: bool) -> GridResult<()> {
    let mut reader = quick_xml::Reader::from_reader(bytes);
    let reason = "drawing or control formula";
    loop {
        match reader.read_event().map_err(|_| reason)? {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.local_name();
                if local && name.as_ref().ends_with(b"Anchor") {
                    return Err("cannot shift drawing anchors");
                }
                if name.as_ref().starts_with(b"Fmla") {
                    return Err(reason);
                }
                // Check every occurrence. Even a repeated attribute with
                // a nonempty link must prevent the edit.
                for attr in tag.unchecked_attributes() {
                    let attr = attr.map_err(|_| reason)?;
                    let key = attr.key.local_name();
                    let key = key.as_ref();
                    if !attr.value.is_empty()
                        && (key.starts_with(b"fmla")
                            || key == b"textlink"
                            || key == b"macro"
                            || key == b"linkedCell"
                            || key == b"listFillRange")
                    {
                        return Err(reason);
                    }
                }
            },
            Event::Eof => return Ok(()),
            Event::DocType(_) => return Err(reason),
            _ => {},
        }
    }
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

fn references_sheet(scope: &SheetScope, sheets: &[Arc<SheetData>], sheet: usize) -> bool {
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

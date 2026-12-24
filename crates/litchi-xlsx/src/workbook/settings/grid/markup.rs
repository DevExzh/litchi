//! Reference-free producer metadata and the two rule extensions that the
//! grid scanner can process with their base SpreadsheetML counterparts.

use super::GridResult;
use quick_xml::name::{Namespace, ResolveResult};

const X14: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &[u8] = b"http://schemas.microsoft.com/office/excel/2006/main";
pub(super) const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";

pub(super) fn extension(
    ns: ResolveResult<'_>,
    name: &[u8],
    workbook: bool,
    empty: bool,
) -> GridResult<()> {
    let uri = match ns {
        ResolveResult::Bound(Namespace(uri)) => uri,
        _ => return Err("unbound extension namespace"),
    };
    const MAC: &[u8] = b"http://schemas.microsoft.com/office/mac/excel/2008/main";
    const X15: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    const REVISION: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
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

pub(super) fn check_parts(opc: &litchi_opc::OpcPackage) -> crate::Result<()> {
    for part in opc.iter_parts() {
        let ty = part.content_type();
        static BLOCKED: [(&str, &str); 7] = [
            ("pivot", "pivot source"),
            ("chart", "chart reference"),
            ("table+xml", "table formula"),
            ("queryTable", "query table"),
            ("revision", "revision history"),
            ("volatileDependencies", "volatile cell"),
            ("controlproperties", "control property"),
        ];
        for (kind, reason) in &BLOCKED {
            if ty.contains(kind) {
                return Err(super::unsupported(reason));
            }
        }
        // Inspect linked drawings on unedited sheets too. A shape or form
        // control can refer to cells on any worksheet.
        if ty.contains("drawing")
            || ty.contains("vmlDrawing")
            || part.partname().as_str().ends_with(".vml")
            || part.partname().as_str().contains("/drawings/")
        {
            let xml = std::str::from_utf8(opc.get_part(part.partname())?.blob())
                .map_err(|_| super::invalid())?;
            if [
                "textlink",
                "Fmla",
                "fmla",
                "linkedCell",
                "listFillRange",
                "macro",
            ]
            .iter()
            .any(|s| xml.contains(s))
            {
                return Err(super::unsupported("drawing or control formula"));
            }
        }
    }
    Ok(())
}

pub(super) fn uri(value: &str, book: bool) -> GridResult<()> {
    if value == "http://schemas.microsoft.com/office/mac/excel/2008/main" {
        return Ok(());
    }
    let known: &[&str] = if book {
        &[
            "{7523E5D3-25F3-A5E0-1632-64F254C22452}",
            "{79F54976-1DA5-4618-B147-4CDE4B953A38}",
            "{140A7094-0E35-4892-8432-C4D2E57EDEB5}",
            "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
            "{7626C862-2A13-11E5-B345-FEFF819CDC9F}",
            "{D14903EA-33C4-47F7-8F05-3474C54BE107}",
        ]
    } else {
        &[
            "{64002731-A6B0-56B0-2670-7721B7C09600}",
            "{78C0D931-6437-407d-A8EE-F0AAD7539E65}",
            "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}",
            "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}",
        ]
    };
    if known.iter().any(|s| value.eq_ignore_ascii_case(s)) {
        Ok(())
    } else {
        Err("unsupported workbook or worksheet extension")
    }
}

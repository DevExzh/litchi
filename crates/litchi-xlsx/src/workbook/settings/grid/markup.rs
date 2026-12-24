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
    if workbook && matches!((uri,name),
        (b"http://schemas.microsoft.com/office/spreadsheetml/2014/revision",b"revisionPtr") |
        (b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"|X14,b"workbookPr") |
        (b"http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures",b"calcFeatures"|b"feature") |
        (b"http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion",b"version") |
        (b"http://schemas.libreoffice.org/",b"extCalcPr")
    ){return Ok(());}
    if !workbook
        && matches!(
            (uri, name),
            (
                X14,
                b"conditionalFormattings"
                    | b"conditionalFormatting"
                    | b"cfRule"
                    | b"cfvo"
                    | b"dataBar"
                    | b"iconSet"
                    | b"colorScale"
                    | b"color"
                    | b"fillColor"
                    | b"borderColor"
                    | b"negativeFillColor"
                    | b"negativeBorderColor"
                    | b"axisColor"
                    | b"cfIcon"
                    | b"dataValidations"
                    | b"dataValidation"
                    | b"formula1"
                    | b"formula2"
                    | b"id"
                    | b"dxf"
                    | b"ignoredErrors"
                    | b"ignoredError"
            ) | (XM, b"f" | b"sqref")
        )
    {
        return Ok(());
    }
    if !workbook
        && empty
        && matches!(
            (uri, name),
            (X14, b"sheetPr" | b"sheetView" | b"worksheetPr")
                | (
                    b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
                    b"sheetPr"
                )
        )
    {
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
            ("ctrlProp", "control property"),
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
            || ty.contains("controlproperties")
            || part.partname().as_str().ends_with(".vml")
        {
            let xml = std::str::from_utf8(opc.get_part(part.partname())?.blob())
                .map_err(|_| super::invalid())?;
            if [
                "textlink",
                "Fmla",
                "fmla",
                "linkedCell",
                "listFillRange",
                "macro=",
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
    let known: &[&str] = if book {
        &[
            "{140A7094-0E35-4892-8432-C4D2E57EDEB5}",
            "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
            "{7626C862-2A13-11E5-B345-FEFF819CDC9F}",
            "{D14903EA-33C4-47F7-8F05-3474C54BE107}",
        ]
    } else {
        &[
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

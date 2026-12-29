//! Native Office embedding types shared by the document and slide writers.

/// An Office file type with its extension, ProgID, part name and content type.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Office(
    pub &'static str,
    pub &'static str,
    pub &'static str,
    pub &'static str,
);

const DOCUMENT: &str = "Microsoft_Word_Document";
const SHEET: &str = "Microsoft_Excel_Worksheet";
const SHOW: &str = "Microsoft_PowerPoint_Presentation";

/// The file types used for native Office embeddings, with the default for
/// each program first.
#[rustfmt::skip]
pub static OFFICE: &[Office] = &[
    Office("docx", "Word.Document.12", DOCUMENT, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    Office("docm", "Word.DocumentMacroEnabled.12", DOCUMENT, "application/vnd.ms-word.document.macroEnabled.12"),
    Office("dotx", "Word.Document.12", DOCUMENT, "application/vnd.openxmlformats-officedocument.wordprocessingml.template"),
    Office("dotm", "Word.DocumentMacroEnabled.12", DOCUMENT, "application/vnd.ms-word.template.macroEnabled.12"),
    Office("doc", "Word.Document.8", "Microsoft_Word_97-2003_Document", "application/msword"),
    Office("xlsx", "Excel.Sheet.12", SHEET, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    Office("xlsm", "Excel.SheetMacroEnabled.12", SHEET, "application/vnd.ms-excel.sheet.macroEnabled.12"),
    Office("xlsb", "Excel.SheetBinaryMacroEnabled.12", SHEET, "application/vnd.ms-excel.sheet.binary.macroEnabled.12"),
    Office("xltx", "Excel.Sheet.12", SHEET, "application/vnd.openxmlformats-officedocument.spreadsheetml.template"),
    Office("xltm", "Excel.SheetMacroEnabled.12", SHEET, "application/vnd.ms-excel.template.macroEnabled.12"),
    Office("xls", "Excel.Sheet.8", "Microsoft_Excel_97-2003_Worksheet", "application/vnd.ms-excel"),
    Office("pptx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
    Office("pptm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.presentation.macroEnabled.12"),
    Office("ppsx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.slideshow"),
    Office("ppsm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.slideshow.macroEnabled.12"),
    Office("potx", "PowerPoint.Show.12", SHOW, "application/vnd.openxmlformats-officedocument.presentationml.template"),
    Office("potm", "PowerPoint.ShowMacroEnabled.12", SHOW, "application/vnd.ms-powerpoint.template.macroEnabled.12"),
    Office("sldx", "PowerPoint.Slide.12", "Microsoft_PowerPoint_Slide", "application/vnd.openxmlformats-officedocument.presentationml.slide"),
    Office("ppt", "PowerPoint.Show.8", "Microsoft_PowerPoint_97-2003_Presentation", "application/vnd.ms-powerpoint"),
];

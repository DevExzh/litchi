//! Spreadsheet template module.
//!
//! Provides minimal valid templates for creating new Excel workbooks.
//! These templates contain the bare minimum structure required for a valid .xlsx file.
//! Generate a minimal valid workbook.xml content.

/// Creates an empty workbook with one default sheet reference.
#[must_use]
pub fn default_workbook_xml() -> &'static str {
    include_str!("resources/generated/workbook.xml")
}

/// Generate a minimal valid worksheet.xml content.
///
/// Creates an empty worksheet with default column widths.
#[must_use]
pub fn default_worksheet_xml() -> &'static str {
    include_str!("resources/generated/worksheets/sheet1.xml")
}

/// Generate a minimal valid styles.xml content.
///
/// Defines basic cell formats and styles.
#[must_use]
pub fn default_styles_xml() -> &'static str {
    include_str!("resources/generated/styles.xml")
}

/// Generate a minimal valid sharedStrings.xml content.
///
/// Creates an empty shared strings table.
#[must_use]
pub fn default_shared_strings_xml() -> &'static str {
    include_str!("resources/generated/sharedStrings.xml")
}

/// Generate a minimal valid theme.xml content for Excel.
#[must_use]
pub fn default_theme_xml() -> &'static str {
    // The binary workbook's theme name includes two zero-width spaces.
    // Keep the plain name historically returned by the XML template API.
    static XML: std::sync::LazyLock<String> =
        std::sync::LazyLock::new(|| litchi_drawingml::theme::EXCEL_THEME.replace('\u{200b}', ""));
    &XML
}

/// Generate a minimal valid core.xml (core properties) content.
#[must_use]
pub fn default_core_props_xml() -> &'static str {
    include_str!("resources/generated/docProps/core.xml")
}

/// Generate a minimal valid app.xml (extended properties) content for Excel.
#[must_use]
pub fn default_app_props_xml() -> &'static str {
    include_str!("resources/generated/docProps/app.xml")
}

/// Generate the fixed metadata part used when threaded comments are authored.
#[must_use]
pub fn metadata_xml() -> &'static str {
    include_str!("resources/generated/metadata.xml")
}

//! ODS package writer. Rows are emitted in source order, one physical run
//! per empty band. The generated XML writer audits one table at a time.

mod cells;
mod names;
mod numfmt;
mod settings;
mod styles;
mod table;

use crate::shared::odf::{
    meta::meta_xml,
    package::{self, Kind, NAMESPACES, StylesXml},
};
use crate::sheet::model::*;
use crate::{Category, Error, Location, Reason, Result, report::Recorder};
use litchi_core::FileFormat;
use litchi_odf_common::core::{GeneratedXmlEnvelope, GeneratedXmlLimits};

pub(in crate::sheet) fn write(
    book: &Workbook,
    iso_dates: &std::collections::HashSet<u32>,
    rec: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let options = rec.options();
    let err = |e| Error::write(FileFormat::Ods, e);
    let styles = styles::Styles::new(book, rec)?;
    losses(book, rec)?;
    let prefix = format!(
        r#"<office:document-content{NAMESPACES} xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"><office:automatic-styles>{}</office:automatic-styles><office:body><office:spreadsheet>"#,
        styles.xml
    );
    let suffix = b"</office:spreadsheet></office:body></office:document-content>";
    let envelope =
        GeneratedXmlEnvelope::try_new_with_prelude(prefix.as_bytes(), suffix).map_err(err)?;
    let bytes = usize::try_from(options.reopen_limits.max_entry_bytes)
        .unwrap_or(usize::MAX)
        .min(GeneratedXmlLimits::BYTE_CEILING);
    let xml_limits = GeneratedXmlLimits::new(
        bytes,
        256,
        GeneratedXmlLimits::EVENT_CEILING,
        options
            .limits
            .max_xml_attributes
            .min(GeneratedXmlLimits::ATTRIBUTE_CEILING),
        GeneratedXmlLimits::TOKEN_BYTE_CEILING,
        GeneratedXmlLimits::TEXT_BYTE_CEILING,
    )
    .map_err(|e| err(litchi_core::Error::InvalidFormat(e.to_string())))?;
    let output = package::write(Kind::Spreadsheet, options, |pkg| {
        let mut names = String::new();
        names::write_names(&mut names, book, NameScope::Workbook, rec)?;
        let mut tables = book.sheets.iter().enumerate();
        let mut calculation = Some(if book.date1904 {
            "1904-01-01"
        } else {
            "1899-12-30"
        });
        let mut failure = None;
        let generated=pkg.writer().add_generated_xml("content.xml","text/xml",envelope,xml_limits,bytes,|fragment|{
            if let Some(epoch)=calculation.take(){
                write!(fragment,r#"<table:calculation-settings table:use-regular-expressions="false" table:use-wildcards="true"><table:null-date table:date-value="{epoch}"/></table:calculation-settings>"#)?;
                return Ok(true);
            }
            if let Some((sheet,tab))=tables.next() {
                if let Err(error)=table::write_table(fragment,cells::Cells{book,iso_dates,styles:&styles,sheet},tab,rec) {
                    failure=Some(error);
                    return Err(litchi_core::Error::InvalidFormat("cannot write ODS table".into()));
                }
                return Ok(true);
            }
            if !names.is_empty(){
                fragment.write_all(names.as_bytes())?;
                names.clear();
                return Ok(true);
            }
            Ok(false)
        });
        if let Some(error) = failure {
            return Err(error);
        }
        generated.map_err(|e| err(e.into_core_error()))?;
        pkg.add_xml(
            "styles.xml",
            StylesXml {
                styles: styles.data.clone(),
                ..StylesXml::default()
            }
            .to_xml()
            .as_bytes(),
        )?;
        pkg.add_xml("settings.xml", settings::settings(book).as_bytes())?;
        pkg.add_xml("meta.xml", meta_xml(&book.properties).as_bytes())
    })?;
    let limits = options.reopen_limits;
    let source_limits = litchi_odf_common::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)
        .and_then(|b| b.max_entry_bytes(limits.max_entry_bytes))
        .and_then(|b| b.max_aggregate_bytes(limits.max_aggregate_bytes))
        .and_then(|b| b.build())
        .map_err(|e| Error::write(FileFormat::Ods, e))?;
    let open = litchi_ods::OpenOptions::new().source_limits(source_limits);
    let pkg = litchi_ods::Package::from_bytes_with_options(&output, open)
        .map_err(|e| Error::write(FileFormat::Ods, e))?;
    let reopened = pkg
        .workbook()
        .map_err(|e| Error::write(FileFormat::Ods, e))?;
    if !reopened
        .sheets()
        .iter()
        .map(|s| &s.name)
        .eq(book.sheets.iter().map(|s| &s.name))
    {
        return Err(err(litchi_core::Error::InvalidFormat(
            "reopened ODS sheet names differ from the workbook".into(),
        )));
    }
    Ok(output)
}

fn losses(book: &Workbook, rec: &mut Recorder<'_>) -> Result<()> {
    for (present, category) in [
        (!book.external_books.is_empty(), Category::ExternalLinks),
        (
            book.protection != WorkbookProtection::default(),
            Category::Protection,
        ),
        (book.first_visible_sheet != 0, Category::SheetViews),
        (
            book.styles.cell_styles.iter().any(|s| s.builtin.is_none()),
            Category::Styles,
        ),
    ] {
        if present {
            rec.dropped(category, Location::Document, Reason::NotYetSupported)?;
        }
    }
    for (sheet, s) in book.sheets.iter().enumerate() {
        let loc = Location::Sheet { sheet };
        let v = &s.view;
        for (present, cat) in [
            (!s.hyperlinks.is_empty(), Category::Hyperlinks),
            (!s.comments.is_empty(), Category::Comments),
            (
                !s.conditional_formats.is_empty(),
                Category::ConditionalFormatting,
            ),
            (!s.validations.is_empty(), Category::DataValidation),
            (
                s.protection != SheetProtection::default(),
                Category::Protection,
            ),
            (s.autofilter.is_some(), Category::AutoFilters),
            (
                s.page_setup != PageSetup::default(),
                Category::PrintSettings,
            ),
            (
                s.tab_color.is_some()
                    || s.visibility == Visibility::VeryHidden
                    || matches!(v.pane, Some(Pane::Split { .. }))
                    || !v.headers
                    || !v.zeros
                    || v.formulas
                    || v.right_to_left
                    || v.page_layout_break
                    || v.selection.len() > 1,
                Category::SheetViews,
            ),
            (
                s.rows.values().any(|r| r.outline != 0 || r.collapsed)
                    || s.columns.iter().any(|c| c.outline != 0 || c.collapsed),
                Category::Dimensions,
            ),
        ] {
            if present {
                rec.dropped(cat, loc, Reason::NotYetSupported)?;
            }
        }
        if !s.columns.is_empty() || s.default_column_width.is_some() {
            rec.degraded(Category::Dimensions, loc, Reason::Approximated)?;
        }
    }
    Ok(())
}

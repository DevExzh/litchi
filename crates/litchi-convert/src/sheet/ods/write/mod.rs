//! ODS package writer. Rows are emitted in source order, one physical run
//! per empty band. The package writer audits complete row or table fragments.

mod audit;
mod cells;
mod names;
mod notes;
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
use litchi_odf_common::core::{GeneratedXmlEnvelope, GeneratedXmlLimits, GeneratedXmlReport};

// The full ODS reader scans named definitions in every content.xml member.
const MAX_CONTENT_BYTES: usize = 16 * 1024 * 1024;

#[cfg(test)]
fn write(
    book: &Workbook,
    iso_dates: &std::collections::HashSet<u32>,
    rec: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    write_with_page(
        book,
        iso_dates,
        &[],
        &Default::default(),
        rec,
        StylesXml::default(),
    )
}

pub(in crate::sheet) fn write_with_page(
    book: &Workbook,
    iso_dates: &std::collections::HashSet<u32>,
    storage: &[SheetStorage],
    objects: &litchi_xlsx::authoring::ObjectParts,
    rec: &mut Recorder<'_>,
    page: StylesXml,
) -> Result<Vec<u8>> {
    let options = rec.options();
    let err = |e| Error::write(FileFormat::Ods, e);
    let styles = styles::Styles::new(book, rec)?;
    losses(book, objects, rec)?;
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
        let report = content(pkg, book, iso_dates, storage, &styles, xml_limits, rec)?;
        check_entry_size(report.bytes(), MAX_CONTENT_BYTES)?;
        pkg.add_xml(
            "styles.xml",
            StylesXml {
                styles: styles.data.clone(),
                ..page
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
    let reopen_error = |error| match error {
        litchi_odf_common::Error::Limit {
            kind:
                litchi_odf_common::LimitKind::Source(litchi_odf_common::SourceLimitKind::EntryBytes),
            observed,
            maximum,
        } => Error::LimitExceeded {
            limit: crate::LimitKind::EntryBytes,
            observed,
            maximum,
        },
        litchi_odf_common::Error::Limit {
            kind:
                litchi_odf_common::LimitKind::RawXml(litchi_odf_common::RawXmlLimitKind::Attributes),
            observed,
            maximum,
        } => Error::LimitExceeded {
            limit: crate::LimitKind::XmlAttributes,
            observed,
            maximum,
        },
        other => Error::write(FileFormat::Ods, other),
    };
    let pkg = litchi_ods::Package::from_bytes_with_options(&output, open).map_err(reopen_error)?;
    let reopened = pkg.workbook().map_err(reopen_error)?;
    audit::check(book, reopened.sheets(), &styles, iso_dates)?;
    Ok(output)
}

fn content(
    pkg: &mut package::Package<'_>,
    book: &Workbook,
    iso_dates: &std::collections::HashSet<u32>,
    storage: &[SheetStorage],
    styles: &styles::Styles,
    limits: GeneratedXmlLimits,
    rec: &mut Recorder<'_>,
) -> Result<GeneratedXmlReport> {
    // Row and cell elements inherit the table namespace. Repeating a prefix at
    // every position can put otherwise admissible sheets over the member limit.
    let mut prefix = format!(
        r#"<office:document-content{NAMESPACES} xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0">{}<office:automatic-styles>{}</office:automatic-styles><office:body><office:spreadsheet xmlns="urn:oasis:names:tc:opendocument:xmlns:table:1.0">"#,
        styles.faces, styles.xml
    );
    let suffix = "</office:spreadsheet></office:body></office:document-content>";
    let epoch = if book.date1904 {
        "1904-01-01"
    } else {
        "1899-12-30"
    };
    let calculation = format!(
        r#"<table:calculation-settings table:case-sensitive="false" table:automatic-find-labels="false" table:use-regular-expressions="false" table:use-wildcards="true"><table:null-date table:date-value="{epoch}"/></table:calculation-settings>"#
    );
    let blanks = |sheet: usize| storage.get(sheet).map_or(&[][..], |b| b.blanks.as_slice());
    let envelope = |start: &str, end: &str| {
        GeneratedXmlEnvelope::try_new_with_prelude(start.as_bytes(), end.as_bytes())
            .map_err(|e| pkg.error(litchi_odf_common::core::PackageWriterError::Core(e)))
    };
    if let [sheet] = book.sheets.as_slice()
        && book.names.is_empty()
    {
        let notes = notes::Notes::new(sheet);
        let (cells, runs) = notes.grid(sheet, blanks(0));
        let model = cells::Cells {
            book,
            iso_dates,
            styles,
            sheet: 0,
            cells: &cells,
            storage: storage.first(),
            runs: &runs,
            notes,
        };
        let columns = table::columns(&model, sheet);
        prefix.push_str(&calculation);
        prefix.push_str(&table::opening(&model, sheet, &columns));
        prefix.push_str("<table:table-rows>");
        let suffix = format!("</table:table-rows></table:table>{suffix}");
        let shell = envelope(&prefix, &suffix)?;
        let mut send = content_sink(prefix.len() + suffix.len(), limits.max_bytes());
        let mut next = table::rows(&model, sheet, &columns);
        let mut row = String::new();
        return pkg.generated_xml("content.xml", shell, limits, |sink| {
            if !next(&mut row, rec)? {
                return Ok(false);
            }
            send(sink, &row)?;
            Ok(true)
        });
    }
    let shell = envelope(&prefix, suffix)?;
    let mut send = content_sink(prefix.len() + suffix.len(), limits.max_bytes());
    let mut calculations = Some(calculation);
    let mut tables = book.sheets.iter().enumerate();
    let mut names = String::new();
    names::write_names(&mut names, book, NameScope::Workbook, rec)?;
    pkg.generated_xml("content.xml", shell, limits, |sink| {
        if let Some(xml) = calculations.take() {
            send(sink, &xml)?;
        } else if let Some((index, sheet)) = tables.next() {
            let notes = notes::Notes::new(sheet);
            let (cells, runs) = notes.grid(sheet, blanks(index));
            let model = cells::Cells {
                book,
                iso_dates,
                styles,
                sheet: index,
                cells: &cells,
                storage: storage.get(index),
                runs: &runs,
                notes,
            };
            table::write_table(model, sheet, rec, |xml| send(sink, xml))?;
        } else if !names.is_empty() {
            send(sink, &names)?;
            names.clear();
        } else {
            return Ok(false);
        }
        Ok(true)
    })
}

fn check_entry_size(observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(Error::LimitExceeded {
            limit: crate::LimitKind::EntryBytes,
            observed: observed as u64,
            maximum: maximum as u64,
        });
    }
    Ok(())
}

/// Admit each write before the generated XML fragment buffer enforces the
/// caller's byte limit. A single table can be larger than that buffer.
fn content_sink(
    mut observed: usize,
    maximum: usize,
) -> impl FnMut(&mut dyn std::io::Write, &str) -> Result<()> {
    move |sink, xml| {
        observed = observed.saturating_add(xml.len());
        check_entry_size(observed, maximum)?;
        sink.write_all(xml.as_bytes())
            .map_err(|e| Error::write(FileFormat::Ods, litchi_core::Error::Io(e)))
    }
}

fn losses(
    book: &Workbook,
    objects: &litchi_xlsx::authoring::ObjectParts,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    if !book.external_books.is_empty() {
        rec.dropped_fallback(Category::ExternalLinks)?;
    }
    let meta = &book.properties;
    for (present, category) in [
        (
            meta.identifier.is_some()
                || meta.template.is_some()
                || meta.category.is_some()
                || meta.company.is_some()
                || meta.manager.is_some()
                || meta.content_status.is_some()
                || meta.content_type.is_some()
                || meta.version.is_some()
                || meta.last_printed.is_some()
                || meta.last_backup.is_some()
                || meta.hyperlink_base.is_some()
                || meta.security.is_some(),
            Category::Metadata,
        ),
        (
            book.protection != WorkbookProtection::default(),
            Category::Protection,
        ),
        (book.first_visible_sheet != 0, Category::SheetViews),
        (
            objects.calculation_mode() != litchi_xlsx::calculation_properties::Mode::Automatic,
            Category::Calculation,
        ),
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
        rec.converted(Category::Comments, s.comments.len() as u64);
        let v = &s.view;
        for (present, cat) in [
            (!s.hyperlinks.is_empty(), Category::Hyperlinks),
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
                s.page_setup != PageSetup::default() || objects.first_page_number(sheet).is_some(),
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
                    || v.selected && sheet != book.active_sheet
                    || v.selection.iter().any(|r| {
                        Some((r.first_row, r.first_column)) != v.active_cell
                            || r.first_row != r.last_row
                            || r.first_column != r.last_column
                    }),
                Category::SheetViews,
            ),
            (
                !s.outline_below
                    || !s.outline_right
                    || s.rows.values().any(|r| r.outline != 0 || r.collapsed)
                    || s.columns.iter().any(|c| c.outline != 0 || c.collapsed),
                Category::Dimensions,
            ),
        ] {
            if present {
                rec.dropped(cat, loc, Reason::NotYetSupported)?;
            }
        }
        if s.columns.iter().any(|c| c.width.is_some()) || s.default_column_width.is_some() {
            rec.degraded(Category::Dimensions, loc, Reason::Approximated)?;
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests;

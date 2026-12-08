//! Source features that do not have slots in the workbook model.

use crate::{Category, Error, FileFormat, Location, Reason, Result, report::Recorder};

pub(in crate::sheet) fn xls(package: &litchi_xls::Package, rec: &mut Recorder<'_>) -> Result<()> {
    use litchi_xls::sheet_features::{DrawingKind, FeatureSet};
    let reader = package
        .reader_ref()
        .map_err(|e| Error::read(FileFormat::Xls, e))?;
    for (sheet, tab) in reader.sheets().iter().enumerate() {
        let Some(index) = tab.parsed_worksheet_index() else {
            continue;
        };
        let loc = Location::Sheet { sheet };
        if reader
            .xls_worksheet(index)
            .is_ok_and(|ws| !ws.pivot_tables().is_empty())
        {
            rec.dropped(Category::Pivots, loc, Reason::NotYetSupported)?;
        }
        if let Ok(f) = package.sheet_features(index, FeatureSet::DRAWINGS)
            && f.drawings.iter().any(|d| d.kind == DrawingKind::Picture)
        {
            rec.dropped(Category::Images, loc, Reason::NotYetSupported)?;
        }
    }
    Ok(())
}

pub(in crate::sheet) fn xlsb(package: &litchi_xlsb::Package, rec: &mut Recorder<'_>) -> Result<()> {
    opc(package.opc_package(), FileFormat::Xlsb, rec)?;
    let book = package
        .workbook()
        .map_err(|e| Error::read(FileFormat::Xlsb, e))?;
    for tab in book.sheets() {
        if tab.worksheet_position().is_some() {
            let location = Location::Sheet {
                sheet: tab.position().get(),
            };
            match book.sparklines_by_name(tab.name()) {
                Ok(s) if s.has_block() => {
                    rec.dropped(Category::Sparklines, location, Reason::NotYetSupported)?
                },
                Err(_) => rec.degraded(Category::Sparklines, location, Reason::UnreadableSource)?,
                _ => {},
            }
        }
    }
    Ok(())
}

pub(in crate::sheet) fn opc(
    pkg: &litchi_opc::OpcPackage,
    source: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut categories = std::collections::BTreeSet::new();
    for part in pkg.iter_parts() {
        for rel in part.rels().iter() {
            let category = match rel.reltype().rsplit('/').next() {
                Some("image") => Category::Images,
                Some("chart") if source == FileFormat::Xlsb => Category::Charts,
                Some("pivotTable" | "pivotCacheDefinition") if source == FileFormat::Xlsb => {
                    Category::Pivots
                },
                Some("drawing") if source == FileFormat::Xlsb => Category::Shapes,
                Some("vbaProject") if source == FileFormat::Xlsb => Category::Macros,
                Some("comments" | "threadedComment") if source == FileFormat::Xlsb => {
                    Category::Comments
                },
                _ => continue,
            };
            categories.insert(category);
        }
        if source == FileFormat::Xlsx && part.content_type().ends_with("worksheet+xml") {
            let bytes = pkg
                .get_part(part.partname())
                .map_err(|e| Error::read(source, litchi_xlsx::Error::from(e)))?
                .blob();
            if let Ok(xml) = std::str::from_utf8(bytes)
                && xml.contains("sparklineGroup")
            {
                match litchi_xlsx::sheet::sparklines::parse_groups(xml) {
                    Ok(groups) if !groups.is_empty() => {
                        categories.insert(Category::Sparklines);
                    },
                    Err(_) => rec.degraded(
                        Category::Sparklines,
                        Location::Document,
                        Reason::UnreadableSource,
                    )?,
                    _ => {},
                }
            }
        }
    }
    for category in categories {
        rec.dropped(category, Location::Document, Reason::NotYetSupported)?;
    }
    Ok(())
}

/// Preserve the distinction between an ISO date and a string with identical
/// spelling. Both are interned as text by the native workbook reader.
pub(in crate::sheet) fn iso_dates(
    package: &litchi_xlsx::Package,
    book: &crate::sheet::model::Workbook,
) -> Result<std::collections::HashSet<u32>> {
    use litchi_xlsx::{Cell, Value};
    let mut dates = std::collections::HashSet::new();
    for (source, sheet) in package.workbook().sheets().zip(&book.sheets) {
        for cell in &sheet.cells {
            let crate::sheet::model::Value::Text(id) = cell.value else {
                continue;
            };
            let Some(text) = book.strings.get(id as usize) else {
                continue;
            };
            // Every lexical date begins with a year and a hyphen.
            if !text
                .text
                .as_bytes()
                .get(..10)
                .is_some_and(|s| s[4] == b'-' && s[7] == b'-')
            {
                continue;
            }
            let view = source
                .cell((cell.row, cell.column))
                .map_err(|e| Error::read(FileFormat::Xlsx, e))?;
            let value = match view.stored() {
                Some(Cell::Value(value)) => Some(value),
                Some(Cell::Formula(f)) => f.cached().map(|c| c.value()),
                _ => None,
            };
            if matches!(value, Some(Value::Date(_))) {
                dates.insert(id);
            }
        }
    }
    Ok(dates)
}

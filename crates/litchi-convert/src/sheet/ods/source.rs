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

pub(in crate::sheet) fn opc(
    pkg: &litchi_opc::OpcPackage,
    source: FileFormat,
    workbook: &crate::sheet::model::Workbook,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut categories = std::collections::BTreeSet::new();
    for part in pkg.iter_parts() {
        for rel in part.rels().iter() {
            let category = match rel.reltype().rsplit('/').next() {
                Some("image") => Category::Images,
                Some("externalLink" | "externalLinkPath" | "connections") => {
                    Category::ExternalLinks
                },
                Some("chart" | "chartEx") => Category::Charts,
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
    }
    if source == FileFormat::Xlsx && has_xlsx_sparklines(pkg, rec)? {
        categories.insert(Category::Sparklines);
    }
    // The writer reports these IR features at the workbook or sheet that
    // owns them. Keep a relationship-only finding for otherwise unseen data.
    if !workbook.external_books.is_empty() {
        categories.remove(&Category::ExternalLinks);
    }
    if workbook.sheets.iter().any(|s| !s.comments.is_empty()) {
        categories.remove(&Category::Comments);
    }
    for category in categories {
        rec.dropped_fallback(category)?;
    }
    Ok(())
}

/// Inspect the worksheets linked to the workbook. The cell reader has
/// already decoded these parts. Detached worksheet members stay compressed.
fn has_xlsx_sparklines(pkg: &litchi_opc::OpcPackage, rec: &mut Recorder<'_>) -> Result<bool> {
    use litchi_opc::constants::relationship_type::{STRICT_WORKSHEET, WORKSHEET};
    let read = |e| Error::read(FileFormat::Xlsx, litchi_xlsx::Error::from(e));
    let main = pkg.main_document_part().map_err(read)?;
    let mut found = false;
    for rel in main
        .rels()
        .iter()
        .filter(|rel| !rel.is_external() && matches!(rel.reltype(), WORKSHEET | STRICT_WORKSHEET))
    {
        let uri = rel.target_partname().map_err(read)?;
        let bytes = pkg.get_part(&uri).map_err(read)?.blob();
        if let Ok(xml) = std::str::from_utf8(bytes)
            && xml.contains("sparklineGroups")
        {
            match litchi_xlsx::sheet::sparklines::parse_groups(xml) {
                Ok(groups) if !groups.is_empty() => found = true,
                Err(_) => rec.degraded(
                    Category::Sparklines,
                    Location::Document,
                    Reason::UnreadableSource,
                )?,
                _ => {},
            }
        }
    }
    Ok(found)
}

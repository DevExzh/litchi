//! Read a packaged Calc workbook into the sheet conversion model.

mod links;
mod print;
mod styles;
mod views;

use crate::shared::odf::read::Node;
use crate::shared::odf::{
    package::Kind,
    read::{Expansion, Styles, child, document, limit, package, paragraph},
    units::parse_length,
};
use crate::sheet::{model::*, ods::formula};
use crate::{Category, Error, FileFormat, Location, Reason, Result, TargetLimit, report::Recorder};
use chrono::{NaiveDate, Timelike};
use litchi_odf_common::namespace::*;
use litchi_sheet::formula::{Expr, Target};
use styles::Formats;

const FORMAT: FileFormat = FileFormat::Ods;

/// Maximum number of explicit row records in one worksheet.
const MAX_ROW_RECORDS: u64 = litchi_sheet::formula::MAX_ROW as u64 + 1;

#[cfg(test)]
fn read(input: &[u8], rec: &mut Recorder<'_>) -> Result<Workbook> {
    read_for_target(input, FileFormat::Xlsx, None, rec)
}

pub(in crate::sheet) fn read_for_target(
    input: &[u8],
    target: FileFormat,
    objects: Option<&mut litchi_xlsx::authoring::ObjectParts>,
    rec: &mut Recorder<'_>,
) -> Result<Workbook> {
    read_model(input, target, objects, false, rec)
}

/// Capture physical dimensions before applying the destination writer's
/// character-width units or BIFF print-origin adjustments.
pub(in crate::sheet) fn comparison(
    input: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Workbook> {
    read_model(input, target, None, true, rec)
}

fn read_model(
    input: &[u8],
    target: FileFormat,
    mut objects: Option<&mut litchi_xlsx::authoring::ObjectParts>,
    physical: bool,
    rec: &mut Recorder<'_>,
) -> Result<Workbook> {
    let pkg = package(input, Kind::Spreadsheet, rec.options())?;
    let doc = document(pkg.content_xml(), FORMAT)?;
    let common = pkg.styles_xml().map(|s| document(s, FORMAT)).transpose()?;
    let mut formats = Formats::new(Styles::new(common.iter().chain([&doc])));
    let mut book = Workbook {
        properties: pkg.metadata().cloned().unwrap_or_default(),
        ..Default::default()
    };
    let body = doc
        .descendants()
        .find(|n| n.has_tag_name((OFFICENS, "spreadsheet")))
        .ok_or_else(|| {
            Error::read(
                FORMAT,
                litchi_core::Error::InvalidFormat("missing spreadsheet body".into()),
            )
        })?;
    body.consumed();
    book.protection.structure = matches!(
        body.copied((TABLENS, "structure-protected")),
        Some("true" | "1")
    );
    if has_verifier(body) {
        rec.degraded(
            Category::Protection,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    } else if book.protection.structure && target == FileFormat::Xlsx {
        // SpreadsheetML has lockStructure, but Calc's XLSX importer ignores
        // this flag. Keep the Excel lock and report the reduced portability.
        rec.degraded(
            Category::Protection,
            Location::Document,
            Reason::Approximated,
        )?;
    }
    let settings = child(body, TABLENS, "calculation-settings");
    let epoch = settings
        .and_then(|n| child(n, TABLENS, "null-date"))
        .and_then(|n| n.copied((TABLENS, "date-value")));
    book.date1904 = epoch == Some("1904-01-01");
    if !matches!(epoch, None | Some("1899-12-30" | "1904-01-01")) {
        rec.degraded(
            Category::Calculation,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    formats.set_default(&mut book, rec)?;
    if target == FileFormat::Xlsb
        && book
            .styles
            .cell_xfs
            .first()
            .is_some_and(|xf| *xf != Xf::default())
    {
        rec.degraded(
            Category::CellStyles,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    formats.named_styles(common.iter().chain([&doc]), &mut book, target, rec)?;
    // A default-style attribute alone does not unlock implicit Calc
    // cells. Avoid making it the binary workbook's global permission.
    // Explicit named and local styles still resolve their own locks.
    let implicit_lock = target == FileFormat::Xlsb
        && !book.styles.cell_xfs[0].locked
        && formats.styles.get("table-cell", "Default").is_none()
        && body.children().any(|t| {
            t.has_tag_name((TABLENS, "table"))
                && matches!(t.attribute((TABLENS, "protected")), Some("true" | "1"))
        });
    if implicit_lock {
        book.styles.cell_xfs[0].locked = true;
    }
    let digit_width = default_digit_width(&book.styles, target).unwrap_or(111);
    let mut retained = 0u64;
    let mut binary_cells = 0u64;
    let mut ambiguous_outline = None;
    let mut cell_destinations = false;
    let mut has_formulas = false;
    // Row properties stay runs until every sheet has been counted.
    let mut row_runs = Vec::<(usize, u32, u32, RowInfo)>::new();
    let mut row_bytes = 0u64;
    for table in body
        .children()
        .filter(|n| n.has_tag_name((TABLENS, "table")))
    {
        table.consumed();
        let i = book.sheets.len();
        let loc = Location::Sheet { sheet: i };
        let mut sheet = Sheet::new(table.copied((TABLENS, "name")).unwrap_or("Sheet"));
        if formats.styles.property(
            "table",
            table.copied((TABLENS, "style-name")).unwrap_or(""),
            "table-properties",
            TABLENS,
            "display",
        ) == Some("false")
        {
            sheet.visibility = Visibility::Hidden;
        }
        sheet.protection.protected =
            matches!(table.copied((TABLENS, "protected")), Some("true" | "1"));
        if sheet.protection.protected && (implicit_lock || !book.styles.cell_xfs[0].locked) {
            // Calc can keep an implicit cell locked despite an unlocked
            // default style. The Excel writers apply the workbook XF.
            rec.degraded(Category::Protection, loc, Reason::Approximated)?;
        }
        if has_verifier(table)
            || table
                .children()
                .any(|n| n.is_element() && n.tag_name().name() == "table-protection")
        {
            rec.degraded(Category::Protection, loc, Reason::NotRepresentable)?;
        }
        let explicit_page = print::layout(table, &formats.styles);
        let physical_widths = explicit_page.is_some();
        if let Some(mut setup) = explicit_page {
            if !physical
                && target == FileFormat::Xls
                && let Some(margins) = setup.margins.as_mut()
            {
                // Calc's BIFF print path adds one point at the grid origin.
                // Keep the same physical origin as the XML page layout.
                for index in [0, 2] {
                    margins[index] = (margins[index] - 1.0 / 72.0).max(0.0);
                }
            }
            sheet.page_setup = setup;
        }
        let mut titles = print::Titles::default();
        let mut first = 0u32;
        let mut conditional_columns = Vec::new();
        let mut column_groups = Outline::default();
        for col in members(table, "table-column") {
            col.consumed();
            let count = repeat(col, "number-columns-repeated");
            let end = first
                .saturating_add(count)
                .min(litchi_sheet::formula::MAX_COLUMN + 1);
            titles.include(col, table, first..end, false, rec, loc)?;
            let hidden = col
                .copied((TABLENS, "visibility"))
                .is_some_and(|s| s != "visible");
            let (outline, summary, ambiguous) =
                column_groups.member(col, table, "table-column-group", first, hidden);
            if ambiguous {
                rec.degraded(
                    Category::Dimensions,
                    Location::Column {
                        sheet: i,
                        column: first,
                    },
                    Reason::Approximated,
                )?;
            }
            if outline > 7 {
                rec.degraded(Category::Dimensions, loc, Reason::NotRepresentable)?;
            }
            if end > first {
                let style = col.copied((TABLENS, "style-name")).unwrap_or("");
                let width = formats
                    .styles
                    .property(
                        "table-column",
                        style,
                        "table-column-properties",
                        STYLENS,
                        "column-width",
                    )
                    .and_then(parse_length)
                    .and_then(|length| {
                        // Calc quantizes physical widths to twips. Excel
                        // expresses these in digits of the Normal font.
                        if physical {
                            length.twips().map(|v| v.value as f64)
                        } else if physical_widths {
                            // BIFF8 truncates the character count to 1/256
                            // before conversion back to integral twips.
                            let bias = f64::from(target == FileFormat::Xls);
                            length
                                .twips()
                                .map(|v| (v.value as f64 + bias) / f64::from(digit_width))
                        } else {
                            length.emu().map(|v| v.value as f64 / (9525.0 * 7.0))
                        }
                    });
                let default_style = col.copied((TABLENS, "default-cell-style-name"));
                if let Some(node) = default_style.and_then(|name| formats.conditional_style(name)) {
                    conditional_columns.push((first, end, node));
                }
                let xf = default_style
                    .map(|s| formats.xf(s, 0, &mut book, loc, rec))
                    .transpose()?;
                sheet.columns.push(ColumnInfo {
                    first,
                    last: end - 1,
                    width,
                    xf,
                    hidden,
                    outline: outline.min(7) as u8,
                    collapsed: summary,
                });
            }
            first = end;
        }
        // A default applies beyond the last used cell, so only switch defaults
        // when we know the properties of every row through the grid edge.
        let mut covered = 0;
        let mut hidden_rows = 0;
        let mut heights = std::collections::BTreeMap::new();
        for row in members(table, "table-row") {
            let count = repeat(row, "number-rows-repeated")
                .min(litchi_sheet::formula::MAX_ROW + 1 - covered);
            covered += count;
            *heights
                .entry(row_height(&formats.styles, row))
                .or_insert(0u32) += count;
            if row
                .attribute((TABLENS, "visibility"))
                .is_some_and(|v| v != "visible")
            {
                hidden_rows += count;
            }
            if covered == litchi_sheet::formula::MAX_ROW + 1 {
                break;
            }
        }
        let full = covered == litchi_sheet::formula::MAX_ROW + 1;
        if full {
            sheet.default_row_height = heights
                .into_iter()
                .max_by_key(|&(_, n)| n)
                .and_then(|(h, _)| h);
        }
        let hidden_default = full && hidden_rows > covered / 2;
        if hidden_default {
            if target == FileFormat::Xlsx {
                if let Some(parts) = objects.as_deref_mut() {
                    parts.set_rows_hidden_by_default(i, true);
                }
            } else {
                rec.degraded(Category::Dimensions, loc, Reason::NotYetSupported)?;
            }
        }
        // A Calc default applies only through the declared cells. A whole
        // Excel column can otherwise unlock new rows on a protected sheet.
        // A column XF is exact when every row declares the whole styled
        // band, even on a grid represented by only a few repeat records.
        let styled_end = sheet
            .columns
            .iter()
            .rev()
            .find(|band| band.xf.is_some_and(|id| id != 0))
            .map_or(0, |band| band.last + 1);
        let inline_columns = styled_end != 0
            && (!full
                || members(table, "table-row").any(|n| {
                    let mut width = 0u32;
                    for cell in n.children().filter(|c| {
                        c.has_tag_name((TABLENS, "table-cell"))
                            || c.has_tag_name((TABLENS, "covered-table-cell"))
                    }) {
                        width = width.saturating_add(repeat(cell, "number-columns-repeated"));
                        if width >= styled_end {
                            return false;
                        }
                    }
                    true
                }));
        let mut row_records = 0u64;
        let mut grid = Grid {
            cell_destinations: &mut cell_destinations,
            has_formulas: &mut has_formulas,
            conditional_columns,
            inline_columns,
            book: &mut book,
            formats: &mut formats,
            rec,
            index: i,
            retained: &mut retained,
            binary_cells: &mut binary_cells,
            hidden_default,
            target,
        };
        let mut row = 0u32;
        let mut row_groups = Outline::default();
        for n in members(table, "table-row") {
            let (outline, summary, ambiguous) =
                row_groups.member(n, table, "table-row-group", row, row_hidden(n));
            if outline > 7 {
                grid.rec
                    .degraded(Category::Dimensions, loc, Reason::NotRepresentable)?;
            }
            if ambiguous {
                ambiguous_outline.get_or_insert(Location::Row { sheet: i, row });
            }
            let group = RowInfo {
                outline: outline.min(7) as u8,
                collapsed: summary,
                ..Default::default()
            };
            if let Some((first, last, info)) = grid.row(&mut sheet, n, row, group)? {
                if target == FileFormat::Xls && last > 65_536 {
                    grid.rec.degraded(
                        Category::Dimensions,
                        Location::Row {
                            sheet: i,
                            row: first.max(65_536),
                        },
                        Reason::ExceedsTargetLimit {
                            limit: TargetLimit::Rows,
                            value: u64::from(last),
                            maximum: 65_536,
                        },
                    )?;
                }
                row_records = row_records.saturating_add(u64::from(last - first));
                if row_records > MAX_ROW_RECORDS {
                    return Err(limit(
                        FORMAT,
                        litchi_odf_common::SemanticLimitKind::CachedRows,
                        row_records,
                        MAX_ROW_RECORDS,
                    ));
                }
                // Bound storage across sheets before expanding any of these runs.
                row_bytes = row_bytes
                    .saturating_add(u64::from(last - first) * size_of::<(u32, RowInfo)>() as u64);
                let maximum = litchi_odf_common::SemanticLimits::default().max_content_bytes();
                if row_bytes > maximum {
                    return Err(limit(
                        FORMAT,
                        litchi_odf_common::SemanticLimitKind::ContentBytes,
                        row_bytes,
                        maximum,
                    ));
                }
                if let Some(b) = &grid.rec.options().budget {
                    b.consume(litchi_core::Resource::Objects, u64::from(last - first))
                        .map_err(Error::Budget)?;
                }
                if info.collapsed && last - first > 1 {
                    // Only the first row follows the group that closed before it.
                    row_runs.push((i, first, first + 1, info));
                    row_runs.push((
                        i,
                        first + 1,
                        last,
                        RowInfo {
                            collapsed: false,
                            ..info
                        },
                    ));
                } else {
                    row_runs.push((i, first, last, info));
                }
            }
            let end = row.saturating_add(repeat(n, "number-rows-repeated"));
            titles.include(
                n,
                table,
                row..end.min(litchi_sheet::formula::MAX_ROW + 1),
                true,
                grid.rec,
                loc,
            )?;
            row = end;
        }
        if inline_columns {
            for band in &mut sheet.columns {
                band.xf = None;
            }
        }
        for n in table
            .descendants()
            .filter(|n| n.has_tag_name((CALCEXTNS, "conditional-format")))
        {
            let ranges = n
                .consumed()
                .map_attribute((CALCEXTNS, "target-range-address"), cell_range)
                .into_iter()
                .collect::<Vec<_>>();
            for rule in n.children().filter(Node::is_element) {
                formats.conditional(&mut sheet, &mut book, rule, ranges.clone(), loc, rec)?;
            }
        }
        // BIFF8's conditional writer only transports font and fill.
        if target == FileFormat::Xls
            && sheet
                .conditional_formats
                .iter()
                .any(|cf| cf.style.number_format.is_some() || cf.style.border.is_some())
        {
            rec.degraded(
                Category::ConditionalFormatting,
                loc,
                Reason::NotRepresentable,
            )?;
        }
        formats.fit_exponents(&mut sheet, &book.styles);
        disjoint_merges(&mut sheet.merges, i, rec)?;
        print::settings(table, i, &sheet.name, titles, target, &mut book, rec)?;
        names(table, NameScope::Sheet(i), &mut book, rec)?;
        book.sheets.push(sheet);
    }
    for (i, first, last, info) in row_runs {
        if let Some(parts) = objects.as_deref_mut() {
            parts
                .add_row_run(i, first..last, info)
                .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
        } else {
            book.sheets[i].rows.extend((first..last).map(|r| (r, info)));
        }
    }
    names(body, NameScope::Workbook, &mut book, rec)?;
    if target == FileFormat::Xls && book.names.iter().any(|n| n.name.contains('.')) {
        // BIFF8 readers can expose dotted names as different identifiers.
        rec.degraded(
            Category::DefinedNames,
            Location::Document,
            Reason::Approximated,
        )?;
    }
    if let Some(loc) = ambiguous_outline {
        let sensitive = |expr: &Expr| {
            let mut found = false;
            expr.walk(&mut |e| {
                if let Expr::Call(litchi_sheet::formula::Function::Named(name), _) = e {
                    found |= matches!(name.as_str(), "SUBTOTAL" | "AGGREGATE" | "_xlfn.AGGREGATE");
                }
            });
            found
        };
        if book
            .sheets
            .iter()
            .flat_map(|s| &s.cells)
            .any(|cell| cell.formula.as_ref().is_some_and(|f| sensitive(&f.expr)))
            || book
                .names
                .iter()
                .any(|n| n.formula.as_ref().is_some_and(sensitive))
        {
            rec.degraded(Category::Calculation, loc, Reason::Approximated)?;
        }
        rec.degraded(Category::Dimensions, loc, Reason::Approximated)?;
    }
    audit_calculation(settings, &book, rec)?;
    for n in body.descendants().filter(Node::is_element) {
        let cat = match (n.tag_name().namespace(), n.tag_name().name()) {
            (Some(TABLENS), "tracked-changes") => Category::TrackedChanges,
            (Some(TABLENS), "data-pilot-table") => Category::Pivots,
            (Some(TABLENS), "database-range") => Category::AutoFilters,
            (Some(TABLENS), "content-validation") => Category::DataValidation,
            (Some(TABLENS), "scenario") => Category::Scenarios,
            (Some(TABLENS), "dde-link" | "cell-range-source" | "table-source") => {
                Category::ExternalLinks
            },
            (Some(DRAWNS), "object" | "object-ole") => Category::EmbeddedObjects,
            (Some(CHARTNS), "chart") => Category::Charts,
            (Some(DRAWNS), "image") => Category::Images,
            (
                Some(DRAWNS),
                "custom-shape" | "rect" | "ellipse" | "line" | "text-box" | "polygon" | "polyline"
                | "path" | "connector" | "circle" | "measure" | "regular-polygon" | "caption",
            )
            | (Some(DR3DNS), "scene") => Category::Shapes,
            // A group is reported through its members unless it has none.
            (Some(DRAWNS), "g") if !n.descendants().skip(1).any(|c| c.is_element()) => {
                Category::Shapes
            },
            _ => continue,
        };
        rec.dropped(cat, Location::Document, Reason::NotYetSupported)?;
        n.reported();
    }
    for path in pkg.files().map_err(|e| Error::read(FORMAT, e))? {
        if path.ends_with("/content.xml")
            && pkg
                .package()
                .package()
                .map_err(|e| Error::read(FORMAT, e))?
                .manifest()
                .get_media_type(path.trim_end_matches("content.xml"))
                == Some("application/vnd.oasis.opendocument.chart")
        {
            rec.dropped(
                Category::Charts,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
    }
    doc.finish("content.xml", FORMAT, Some(&formats.styles), rec)?;
    if let Some(d) = &common {
        d.finish("styles.xml", FORMAT, Some(&formats.styles), rec)?;
    }
    let mut rendering = crate::shared::odf::verified::Rendering::new(FORMAT, target);
    let fixed = rendering.fixed_sheets(&doc, common.as_ref(), &formats.styles);
    if !fixed {
        rendering.grid(
            book.sheets.iter().any(|s| !s.cells.is_empty()),
            has_formulas,
            book.sheets.iter().any(|s| !s.merges.is_empty()),
        );
        rendering.part("content.xml", &doc);
        if let Some(d) = &common {
            rendering.part("styles.xml", d);
        }
    }
    crate::shared::odf::read::auxiliary(&pkg, FORMAT, target, rec, &mut rendering, |d, r| {
        views::read(d, &mut book, target, r)
    })?;
    links::resolve(&mut book, cell_destinations, target, rec)?;
    rendering.finish(rec)?;
    if matches!(
        target,
        FileFormat::Xlsx | FileFormat::Xls | FileFormat::Xlsb
    ) {
        crate::shared::odf::equivalence::sheet_defaults(&formats.styles, fixed, rec)?;
    }
    Ok(book)
}

/// Keep the first merge in reading order. At any row the accepted rectangles
/// crossing it have disjoint column intervals.
fn disjoint_merges(merges: &mut Vec<Range>, sheet: usize, rec: &mut Recorder<'_>) -> Result<()> {
    use std::{
        cmp::Reverse,
        collections::{BTreeMap, BinaryHeap},
    };
    if merges.len() < 2 {
        return Ok(());
    }
    merges.sort_unstable_by_key(|r| (r.first_row, r.first_column));
    let mut columns = BTreeMap::new();
    let mut ends = BinaryHeap::new();
    let mut kept = 0;
    for i in 0..merges.len() {
        let range = merges[i];
        while let Some(&Reverse((row, column))) = ends.peek() {
            if row >= range.first_row {
                break;
            }
            ends.pop();
            columns.remove(&column);
        }
        if columns
            .range(..=range.last_column)
            .next_back()
            .is_some_and(|(_, &end)| end >= range.first_column)
        {
            rec.dropped(
                Category::Merges,
                Location::Cell {
                    sheet,
                    row: range.first_row,
                    column: range.first_column,
                },
                Reason::UnreadableSource,
            )?;
            continue;
        }
        ends.push(Reverse((range.last_row, range.first_column)));
        columns.insert(range.first_column, range.last_column);
        merges[kept] = range;
        kept += 1;
    }
    merges.truncate(kept);
    Ok(())
}

/// Excel's collapsed marker on the following row or column can hide
/// visible members. Emit it only when each member was explicitly hidden.
#[derive(Default)]
struct Outline {
    folded: std::collections::HashMap<roxmltree::NodeId, (u32, bool)>,
}

impl Outline {
    /// Returns depth, whether this member hosts a summary marker and whether
    /// the source requested a collapsed outline with visible members.
    fn member(
        &mut self,
        n: Node<'_, '_>,
        table: Node<'_, '_>,
        tag: &str,
        index: u32,
        hidden: bool,
    ) -> (usize, bool, bool) {
        let mut depth = 0;
        let mut ambiguous = false;
        for group in n
            .ancestors()
            .skip(1)
            .take_while(|a| *a != table)
            .filter(|a| a.has_tag_name((TABLENS, tag)))
        {
            depth += 1;
            if matches!(
                group.consumed().copied((TABLENS, "display")),
                Some("false" | "0")
            ) {
                ambiguous |= !hidden;
                let state = self.folded.entry(group.id()).or_insert((index, true));
                state.0 = index;
                state.1 &= hidden;
            }
        }
        let mut summary = false;
        self.folded.retain(|_, (last, all_hidden)| {
            let active = *last == index;
            summary |= !active && *all_hidden;
            active
        });
        (depth, summary, ambiguous)
    }
}

/// Walk structural table wrappers without scanning the contents of every cell.
fn members<'a>(table: Node<'a, 'a>, tag: &'static str) -> impl Iterator<Item = Node<'a, 'a>> {
    let mut stack = vec![table.children()];
    std::iter::from_fn(move || {
        loop {
            let siblings = stack.last_mut()?;
            let Some(n) = siblings.next() else {
                stack.pop();
                continue;
            };
            if n.has_tag_name((TABLENS, tag)) {
                return Some(n);
            }
            if n.tag_name().namespace() == Some(TABLENS)
                && matches!(
                    n.tag_name().name(),
                    "table-header-rows"
                        | "table-header-columns"
                        | "table-rows"
                        | "table-columns"
                        | "table-row-group"
                        | "table-column-group"
                )
            {
                n.consumed();
                stack.push(n.children());
            }
        }
    })
}

fn repeat(n: Node<'_, '_>, attr: &str) -> u32 {
    n.map_attribute((TABLENS, attr), |s| s.parse::<u64>().ok())
        .map(|v| v.clamp(1, u64::from(u32::MAX)) as u32)
        .unwrap_or(1)
}

fn has_verifier(node: Node<'_, '_>) -> bool {
    node.attributes().any(|a| {
        matches!(
            a.name(),
            "protection-key"
                | "protection-key-digest-algorithm"
                | "protection-key-digest-algorithm-2"
        )
    })
}

fn audit_calculation(
    settings: Option<Node<'_, '_>>,
    book: &Workbook,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    use litchi_sheet::formula::{BinaryOp, Function};
    let attr = |key| settings.and_then(|n| n.attribute((TABLENS, key)));
    let boolean = |key, default| match attr(key) {
        Some("true" | "1") => true,
        Some("false" | "0") => false,
        _ => default,
    };
    let case_sensitive = boolean("case-sensitive", true);
    let criteria_differ = !boolean("use-wildcards", false)
        || boolean("use-regular-expressions", true)
        || !boolean("search-criteria-must-apply-to-whole-cell", true);
    let explicit_loss = settings.is_some_and(|n| {
        for key in [
            "case-sensitive",
            "use-wildcards",
            "use-regular-expressions",
            "search-criteria-must-apply-to-whole-cell",
        ] {
            if n.attribute((TABLENS, key)).is_some() {
                n.accept((TABLENS, key));
            }
        }
        n.attributes().any(|a| match a.name() {
            "precision-as-shown"
            | "case-sensitive"
            | "automatic-find-labels"
            | "use-regular-expressions" => !matches!(a.value(), "false" | "0"),
            "search-criteria-must-apply-to-whole-cell" | "use-wildcards" => {
                !matches!(a.value(), "true" | "1")
            },
            "null-year" => a.value() != "1930",
            _ => true,
        }) || n.children().filter(Node::is_element).any(|c| {
            !(c.has_tag_name((TABLENS, "null-date"))
                || (c.has_tag_name((TABLENS, "iteration"))
                    && c.consumed().copied((TABLENS, "status")) == Some("disable")))
        })
    });
    let sensitive = |expr: &Expr| {
        let mut affected = false;
        expr.walk(&mut |node| match node {
            Expr::Call(Function::Named(s), args) if !book.date1904 && s == "DATE" => {
                let modern = if let [y, m, d] = args.as_slice() {
                    match (
                        formula::constant_number(y),
                        formula::constant_number(m),
                        formula::constant_number(d),
                    ) {
                        (Some(year), Some(month), Some(day)) => {
                            NaiveDate::from_ymd_opt(year as i32, month as u32, day as u32)
                                .is_some_and(|date| {
                                    date >= NaiveDate::from_ymd_opt(1900, 3, 1).unwrap()
                                })
                        },
                        _ => false,
                    }
                } else {
                    false
                };
                affected |= !modern;
            },
            Expr::Binary(
                BinaryOp::Eq
                | BinaryOp::Ne
                | BinaryOp::Lt
                | BinaryOp::Le
                | BinaryOp::Gt
                | BinaryOp::Ge,
                a,
                b,
            ) if case_sensitive
                && (formula::constant_number(a).is_none()
                    || formula::constant_number(b).is_none()) =>
            {
                affected = true
            },
            Expr::Call(Function::Named(s), _)
                if (case_sensitive || criteria_differ)
                    && matches!(
                        s.as_str(),
                        "COUNTIF"
                            | "COUNTIFS"
                            | "SUMIF"
                            | "SUMIFS"
                            | "AVERAGEIF"
                            | "AVERAGEIFS"
                            | "_xlfn.MAXIFS"
                            | "_xlfn.MINIFS"
                            | "MATCH"
                            | "LOOKUP"
                            | "VLOOKUP"
                            | "HLOOKUP"
                            | "SEARCH"
                            | "DCOUNT"
                            | "DCOUNTA"
                            | "DSUM"
                            | "DAVERAGE"
                            | "DGET"
                            | "DMAX"
                            | "DMIN"
                            | "DPRODUCT"
                            | "DSTDEV"
                            | "DSTDEVP"
                            | "DVAR"
                            | "DVARP"
                    ) =>
            {
                affected = true
            },
            _ => {},
        });
        affected
    };
    if explicit_loss
        || (book
            .names
            .iter()
            .filter_map(|n| n.formula.as_ref())
            .any(sensitive)
            || book.sheets.iter().any(|s| {
                s.cells
                    .iter()
                    .filter_map(|c| c.formula.as_deref())
                    .any(|f| sensitive(&f.expr))
                    || s.conditional_formats.iter().any(|cf| match &cf.rule {
                        CfRule::Expression(e) => sensitive(e),
                        CfRule::CellIs { formulas, .. } => {
                            case_sensitive || formulas.iter().any(sensitive)
                        },
                        _ => false,
                    })
            }))
    {
        rec.degraded(
            Category::Calculation,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

fn names(
    parent: Node<'_, '_>,
    scope: NameScope,
    book: &mut Workbook,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    for group in parent
        .children()
        .filter(|n| n.has_tag_name((TABLENS, "named-expressions")))
    {
        group.consumed();
        for n in group.children().filter(Node::is_element) {
            if n.has_tag_name((TABLENS, "named-range"))
                || n.has_tag_name((TABLENS, "named-expression"))
            {
                n.consumed();
            }
            let loc = Location::DefinedName {
                index: book.names.len(),
            };
            let name = n.copied((TABLENS, "name")).unwrap_or("");
            let mut computed_reference = false;
            let expr = (|| {
                let base = n
                    .copied((TABLENS, "base-cell-address"))
                    .map(formula::address)
                    .transpose()?;
                let base_sheet = base.as_ref().and_then(|r| match &r.scope {
                    litchi_sheet::formula::SheetScope::Sheet(s) => Some(s.as_str()),
                    _ => None,
                });
                let mut expr = if let Some(s) = n.copied((TABLENS, "cell-range-address")) {
                    formula::address_at(s, base_sheet).map(Expr::Reference)?
                } else {
                    formula::parse_at(n.copied((TABLENS, "expression")).unwrap_or(""), base_sheet)?
                };
                if let Some(base) = base {
                    let Target::Cell(origin) = base.target else {
                        return Err(Reason::ReferenceNotTranslatable);
                    };
                    rebase_name(&mut expr, origin)?;
                    if origin.row != 0 || origin.column != 0 {
                        expr.walk(&mut |node| {
                            computed_reference |= matches!(node, Expr::Call(litchi_sheet::formula::Function::Named(name), _) if name=="OFFSET");
                        });
                    }
                }
                Ok(expr)
            })();
            if computed_reference {
                // OFFSET preserves the current value but changes the named
                // dependency from a relative reference to a computed one.
                rec.degraded(Category::DefinedNames, loc, Reason::Approximated)?;
            }
            match expr {
                Ok(expr) if formula::valid_name(name) => book.names.push(DefinedName {
                    name: name.to_owned(),
                    builtin: None,
                    scope,
                    hidden: false,
                    function: false,
                    comment: None,
                    formula: Some(expr),
                }),
                Err(reason) => rec.dropped(Category::DefinedNames, loc, reason)?,
                _ => rec.dropped(Category::DefinedNames, loc, Reason::NotRepresentable)?,
            }
        }
    }
    Ok(())
}

/// Excel stores relative name references from A1. OFFSET can also express
/// negative offsets without wrapping a coordinate around the target grid.
fn rebase_name(
    expr: &mut Expr,
    base: litchi_sheet::formula::CellRef,
) -> std::result::Result<(), Reason> {
    use litchi_sheet::formula::{CellRef, Function, Reference};
    if base.row == 0 && base.column == 0 {
        return Ok(());
    }
    fn cell(mut c: CellRef, reference: &Reference, base: CellRef) -> Expr {
        let relative = |coord: &mut u32, absolute, origin| {
            if absolute || origin == 0 {
                return 0;
            }
            let delta = i64::from(*coord) - i64::from(origin);
            *coord = delta.max(0) as u32;
            delta.min(0)
        };
        let dr = relative(&mut c.row, c.row_absolute, base.row);
        let dc = relative(&mut c.column, c.column_absolute, base.column);
        let anchor = Expr::Reference(Reference {
            scope: reference.scope.clone(),
            target: Target::Cell(c),
        });
        if dr == 0 && dc == 0 {
            anchor
        } else {
            Expr::Call(
                Function::Named("OFFSET".into()),
                vec![anchor, Expr::Number(dr as f64), Expr::Number(dc as f64)],
            )
        }
    }
    let mut supported = true;
    expr.walk_mut(&mut |node| {
        let Expr::Reference(r) = node else { return };
        match r.target {
            Target::Cell(c) => *node = cell(c, r, base),
            Target::Area(a, b) => {
                let (first, last) = (cell(a, r, base), cell(b, r, base));
                if let (Expr::Reference(a), Expr::Reference(b)) = (&first, &last)
                    && let (Target::Cell(a), Target::Cell(b)) = (a.target, b.target)
                {
                    r.target = Target::Area(a, b);
                } else if let Expr::Call(function, mut args) = first
                    && a.row_absolute == b.row_absolute
                    && a.column_absolute == b.column_absolute
                    && a.row <= b.row
                    && a.column <= b.column
                {
                    // One reference-returning OFFSET works in BIFF8 and BIFF12.
                    // The range operator on two computed endpoints does not.
                    args.push(Expr::Number(f64::from(b.row - a.row + 1)));
                    args.push(Expr::Number(f64::from(b.column - a.column + 1)));
                    *node = Expr::Call(function, args);
                } else {
                    supported = false;
                }
            },
            Target::Rows(a, b) => supported &= base.row == 0 || (a.row_absolute && b.row_absolute),
            Target::Columns(a, b) => {
                supported &= base.column == 0 || (a.column_absolute && b.column_absolute)
            },
            Target::Error => {},
        }
    });
    supported
        .then_some(())
        .ok_or(Reason::ReferenceNotTranslatable)
}

fn cell_range(s: &str) -> Option<Range> {
    match formula::address(s).ok()?.target {
        Target::Cell(c) => Some(Range::new(c.row, c.column, c.row, c.column)),
        Target::Area(a, b) => Some(Range::new(a.row, a.column, b.row, b.column)),
        _ => None,
    }
}

fn row_hidden(n: Node<'_, '_>) -> bool {
    n.copied((TABLENS, "visibility"))
        .is_some_and(|v| v != "visible")
}

/// Advance of a digit in twips for the fonts in the print controls.
/// BIFF writers use their own fixed Normal font. Unsupported metrics
/// remain estimates and do not qualify for strict conversion.
pub(in crate::sheet) fn default_digit_width(
    styles: &crate::sheet::model::Styles,
    target: FileFormat,
) -> Option<u16> {
    if matches!(target, FileFormat::Xls | FileFormat::Xlsb) {
        return Some(111);
    }
    let xf = styles.cell_xfs.first()?;
    let font = styles.fonts.get(xf.font as usize)?;
    if !matches!(font.name.as_str(), "Arial" | "Liberation Sans") {
        return None;
    }
    match font.height {
        160 => Some(89),
        180 => Some(100),
        200 => Some(111),
        _ => None,
    }
}

fn row_height(styles: &Styles<'_>, row: Node<'_, '_>) -> Option<u16> {
    styles
        .property(
            "table-row",
            row.copied((TABLENS, "style-name")).unwrap_or(""),
            "table-row-properties",
            STYLENS,
            "row-height",
        )
        .and_then(parse_length)
        .and_then(|l| l.twips())
        .and_then(|v| u16::try_from(v.value).ok())
}

struct Grid<'a, 'src, 'opts> {
    book: &'a mut Workbook,
    formats: &'a mut Formats<'src>,
    rec: &'a mut Recorder<'opts>,
    index: usize,
    retained: &'a mut u64,
    binary_cells: &'a mut u64,
    cell_destinations: &'a mut bool,
    has_formulas: &'a mut bool,
    conditional_columns: Vec<(u32, u32, Node<'src, 'src>)>,
    inline_columns: bool,
    hidden_default: bool,
    target: FileFormat,
}

impl Grid<'_, '_, '_> {
    /// Reads the cells of a row element and returns the rows its properties
    /// apply to, as a half-open run, when they differ from the defaults.
    fn row(
        &mut self,
        sheet: &mut Sheet,
        n: Node<'_, '_>,
        row: u32,
        group: RowInfo,
    ) -> Result<Option<(u32, u32, RowInfo)>> {
        let loc = Location::Row {
            sheet: self.index,
            row,
        };
        n.consumed();
        let count = repeat(n, "number-rows-repeated");
        let last = row
            .saturating_add(count)
            .min(litchi_sheet::formula::MAX_ROW + 1);
        if n.attribute((TABLENS, "visibility")) == Some("filter") {
            // SUBTOTAL excludes filtered rows even in its include-hidden mode.
            // The worksheet model records only manual visibility.
            self.rec
                .degraded(Category::AutoFilters, loc, Reason::NotRepresentable)?;
        }
        let source_height = row_height(&self.formats.styles, n);
        let height =
            (source_height != sheet.default_row_height).then(|| source_height.unwrap_or(300));
        let row_style = n.copied((TABLENS, "default-cell-style-name"));
        let conditional_row = row_style.and_then(|name| self.formats.conditional_style(name));
        let xf = row_style
            .map(|s| self.formats.xf(s, 0, self.book, loc, self.rec))
            .transpose()?;
        let cells = || {
            n.children().filter(|c| {
                c.has_tag_name((TABLENS, "table-cell"))
                    || c.has_tag_name((TABLENS, "covered-table-cell"))
            })
        };
        // A Calc row default applies to the declared cells, including blank
        // ones. An Excel row XF would also affect every undeclared column.
        let mut inline = false;
        let mut output_xf = xf;
        if self.inline_columns || xf.is_some_and(|id| id != 0 || sheet.protection.protected) {
            let width = cells().fold(0_u32, |width, c| {
                width.saturating_add(repeat(c, "number-columns-repeated"))
            });
            if let Some(id) = xf {
                let row_format = &self.book.styles.cell_xfs[id as usize];
                let mut protection = false;
                let mut display = false;
                let mut appearance = false;
                for col in sheet
                    .columns
                    .iter()
                    .take_while(|b| b.first < width)
                    .filter_map(|b| b.xf)
                    .filter(|col| *col != id)
                {
                    let format = &self.book.styles.cell_xfs[col as usize];
                    protection |=
                        format.locked != row_format.locked || format.hidden != row_format.hidden;
                    display |= format.number_format != row_format.number_format;
                    appearance |= format.font != row_format.font
                        || format.fill != row_format.fill
                        || format.alignment != row_format.alignment
                        || format.border != row_format.border;
                }
                for (uncertain, feature) in [
                    (protection, Category::Protection),
                    (display, Category::NumberFormats),
                    (appearance, Category::CellStyles),
                ] {
                    if uncertain {
                        self.rec.degraded(feature, loc, Reason::Approximated)?;
                    }
                }
            }
            if self.inline_columns
                || (xf.is_some_and(|id| id != 0) && width <= litchi_sheet::formula::MAX_COLUMN)
            {
                let copies = u64::from(width) * u64::from(last.saturating_sub(row));
                if copies.saturating_mul(size_of::<Cell>() as u64)
                    <= crate::shared::odf::read::MAX_EXPANDED_SPACES
                {
                    inline = width != 0;
                    output_xf = inline.then_some(0);
                } else {
                    // Keep explicit values styled, but never widen an unbounded
                    // run of blank overrides to the entire Excel row.
                    output_xf = None;
                    let category = if sheet.protection.protected {
                        Category::Protection
                    } else {
                        Category::CellStyles
                    };
                    self.rec.degraded(category, loc, Reason::Approximated)?;
                }
            }
        }
        let info = RowInfo {
            height,
            xf: output_xf,
            hidden: row_hidden(n),
            ..group
        };
        let default = RowInfo {
            hidden: self.hidden_default,
            ..Default::default()
        };
        let rest = RowInfo {
            collapsed: false,
            ..info
        };
        // A group closes on the first row of the run. All following rows
        // can still inherit the sheet defaults.
        let run = (info != default && row < last).then(|| {
            let end = if rest == default { row + 1 } else { last };
            (row, end, info)
        });
        let first_cell = sheet.cells.len();

        let mut col = 0u32;
        for cell in cells() {
            cell.consumed();
            let columns = repeat(cell, "number-columns-repeated");
            let end = col
                .saturating_add(columns)
                .min(litchi_sheet::formula::MAX_COLUMN + 1);
            // The same conditional definition may be used by an explicit cell,
            // a row and several disjoint column bands. Account for each range.
            if (conditional_row.is_some() || !self.conditional_columns.is_empty())
                && row < last
                && col < end
                && cell.attribute((TABLENS, "style-name")).is_none()
            {
                let mut inherited = |style: Node<'_, '_>, start: u32, stop: u32| -> Result<()> {
                    let loc = Location::Range {
                        sheet: self.index,
                        first_row: row,
                        last_row: last - 1,
                        first_column: start,
                        last_column: stop - 1,
                    };
                    if cell.has_tag_name((TABLENS, "covered-table-cell")) {
                        return self.rec.dropped(
                            Category::ConditionalFormatting,
                            loc,
                            Reason::NotRepresentable,
                        );
                    }
                    for rule in style
                        .children()
                        .filter(|n| n.has_tag_name((STYLENS, "map")))
                    {
                        // Inherited mappings can multiply a single rule across
                        // many cells. Charge each copy before parsing it.
                        self.formats.styles.expansion.charge(
                            (size_of::<ConditionalFormat>() + rule.raw.range().len()) as u64,
                            FORMAT,
                        )?;
                        self.formats.conditional(
                            sheet,
                            self.book,
                            rule,
                            vec![Range::new(row, start, last - 1, stop - 1)],
                            loc,
                            self.rec,
                        )?;
                    }
                    Ok(())
                };
                if let Some(node) = conditional_row {
                    inherited(node, col, end)?;
                } else if row_style.is_none() {
                    let first = self
                        .conditional_columns
                        .partition_point(|(_, stop, _)| *stop <= col);
                    for &(start, stop, node) in self.conditional_columns[first..]
                        .iter()
                        .take_while(|(start, _, _)| *start < end)
                    {
                        inherited(node, col.max(start), end.min(stop))?;
                    }
                }
            }
            if cell.has_tag_name((TABLENS, "covered-table-cell")) {
                let loc = Location::Cell {
                    sheet: self.index,
                    row,
                    column: col,
                };
                // A covered position can override the fill, border and lock
                // even when another cell uses the same style definition.
                if let Some(style) = cell.attribute((TABLENS, "style-name")) {
                    let category = if sheet.protection.protected
                        && self
                            .formats
                            .styles
                            .property(
                                "table-cell",
                                style,
                                "table-cell-properties",
                                STYLENS,
                                "cell-protect",
                            )
                            .is_some()
                    {
                        Category::Protection
                    } else {
                        Category::CellStyles
                    };
                    self.rec.dropped(category, loc, Reason::NotYetSupported)?;
                } else {
                    let first = sheet.columns.partition_point(|b| b.last < col);
                    let mut inherited = xf.is_some_and(|id| id != 0);
                    let mut protection = false;
                    for id in xf.into_iter().chain(
                        sheet.columns[first..]
                            .iter()
                            .take_while(|band| band.first < end)
                            .filter_map(|band| band.xf),
                    ) {
                        inherited |= id != 0;
                        let format = &self.book.styles.cell_xfs[id as usize];
                        protection |= !format.locked || format.hidden;
                    }
                    if sheet.protection.protected && protection {
                        self.rec
                            .dropped(Category::Protection, loc, Reason::NotYetSupported)?;
                    }
                    if inherited {
                        self.rec
                            .dropped(Category::CellStyles, loc, Reason::NotYetSupported)?;
                    }
                }
                if cell.children().any(|c| c.is_element())
                    || cell.attribute((OFFICENS, "value-type")).is_some()
                    || cell.attribute((TABLENS, "formula")).is_some()
                {
                    self.rec
                        .dropped(Category::Cells, loc, Reason::NotRepresentable)?;
                }
                col = col.saturating_add(columns);
                continue;
            }
            let style = cell.copied((TABLENS, "style-name"));
            // Blank gaps outside every styled band stay implicit.
            let inline = inline
                && (xf.is_some_and(|id| id != 0) || {
                    let first = sheet.columns.partition_point(|b| b.last < col);
                    sheet.columns[first..]
                        .iter()
                        .take_while(|b| b.first < end)
                        .any(|b| b.xf.is_some_and(|id| id != 0))
                });
            if inline
                || style.is_some()
                || cell.children().any(|n| n.is_element())
                || cell.attributes().any(|a| {
                    matches!(
                        a.name(),
                        "value-type" | "formula" | "number-columns-spanned" | "number-rows-spanned"
                    )
                })
            {
                let loc = Location::Cell {
                    sheet: self.index,
                    row,
                    column: col,
                };
                if row.saturating_add(count) > last || col.saturating_add(columns) > end {
                    let (limit, value, maximum) = if row.saturating_add(count) > last {
                        (TargetLimit::Rows, row.saturating_add(count), last)
                    } else {
                        (TargetLimit::Columns, col.saturating_add(columns), end)
                    };
                    self.rec.degraded(
                        Category::Dimensions,
                        loc,
                        Reason::ExceedsTargetLimit {
                            limit,
                            value: u64::from(value),
                            maximum: u64::from(maximum),
                        },
                    )?;
                }
                if row < last && col < end {
                    self.cell(
                        sheet,
                        cell,
                        style,
                        Range::new(row, col, last - 1, end - 1),
                        xf,
                        inline,
                    )?;
                }
            }
            col = col.saturating_add(columns);
        }
        let end = sheet.cells.len();
        if end > first_cell {
            // Complete a row before repeating it so the writer can stream its cells in order.
            let width = end - first_cell;
            let extra_rows = last - row - 1;
            if self.target == FileFormat::Xlsb {
                // The binary builder retains the grid while the source cells
                // remain live. It omits default blanks, including XF resets.
                // Count the actual writer slots for one row before repeating it.
                type BinaryRecord = (
                    u32,
                    u32,
                    litchi_core::sheet::CellValue,
                    u32,
                    Option<litchi_xlsb::ParsedFormula>,
                    u16,
                );
                let written = sheet.cells[first_cell..]
                    .iter()
                    .filter(|c| {
                        c.xf != 0 || c.formula.is_some() || !matches!(c.value, Value::Blank)
                    })
                    .count() as u64;
                *self.binary_cells += written * u64::from(last - row);
                let bytes = *self.retained * size_of::<Cell>() as u64
                    + *self.binary_cells * size_of::<BinaryRecord>() as u64;
                let maximum = litchi_odf_common::SemanticLimits::default().max_content_bytes();
                if bytes > maximum {
                    return Err(limit(
                        FORMAT,
                        litchi_odf_common::SemanticLimitKind::ContentBytes,
                        bytes,
                        maximum,
                    ));
                }
            }
            if extra_rows > 0 {
                sheet.cells.reserve(extra_rows as usize * width);
                for repeated in row + 1..last {
                    for i in first_cell..end {
                        let mut cell = sheet.cells[i].clone();
                        cell.row = repeated;
                        if let Some(f) = &mut cell.formula {
                            shift(&mut f.expr, repeated - row, 0);
                            if let FormulaKind::Array(area) = &mut f.kind {
                                area.first_row = repeated;
                                area.last_row = (area.last_row + repeated - row)
                                    .min(litchi_sheet::formula::MAX_ROW);
                            }
                        }
                        sheet.cells.push(cell);
                    }
                }
            }
            // Binary writers have no hidden-row default. Preserve it on populated rows.
            if self.hidden_default && self.target != FileFormat::Xlsx && rest == default {
                sheet.rows.extend((row..last).map(|r| (r, rest)));
            }
        }
        Ok(run)
    }

    fn cell(
        &mut self,
        sheet: &mut Sheet,
        n: Node<'_, '_>,
        style: Option<&str>,
        range: Range,
        row_xf: Option<u32>,
        inline: bool,
    ) -> Result<()> {
        let (r, c) = (range.first_row, range.first_column);
        let loc = Location::Cell {
            sheet: self.index,
            row: r,
            column: c,
        };
        let expansion = &self.formats.styles.expansion;
        let (mut value, fallback) = value(n, expansion, self.book, loc, self.rec)?;
        let formula = n
            .copied((TABLENS, "formula"))
            .map(formula::parse)
            .transpose();
        let formula = match formula {
            Ok(v) => v,
            Err(e) => {
                self.rec.degraded(Category::Formulas, loc, e)?;
                None
            },
        };
        if range.last_row > r && formula.is_some() {
            // Calc can reject a repeated formula row even when the expression
            // is constant. Expanding it into independent rows is a repair.
            self.rec
                .degraded(Category::Formulas, loc, Reason::Approximated)?;
        }
        let mut contains_time = false;
        if let Some(expr) = &formula {
            *self.has_formulas = true;
            // Collect facts once per source expression. Repeated rows and
            // columns shift coordinates but retain the same function calls.
            let mut error_result = false;
            expr.walk(&mut |node| match node {
                Expr::Error(_) => error_result = true,
                Expr::Reference(reference) => error_result |= reference.target == Target::Error,
                Expr::Call(litchi_sheet::formula::Function::Named(name), _) => {
                    contains_time |= temporal_format(node).is_some();
                    *self.cell_destinations |=
                        matches!(name.as_str(), "ADDRESS" | "INDIRECT" | "HYPERLINK");
                },
                _ => {},
            });
            if error_result {
                // The formats have different error vocabularies. Even a
                // cached error constant may re-evaluate to a different error.
                self.rec
                    .degraded(Category::Formulas, loc, Reason::Approximated)?;
            }
            if let Expr::Error(error) = expr {
                value = Value::Error(*error);
            }
        }
        if matches!(value, Value::Text(_))
            && let Some(number) = formula.as_ref().and_then(formula::constant_number)
        {
            // Calc refreshes stale string caches on constant arithmetic formulas.
            self.rec
                .degraded(Category::Cells, loc, Reason::UnreadableSource)?;
            value = Value::Number(number);
        }
        let spans = (
            repeat(n, "number-rows-spanned"),
            repeat(n, "number-columns-spanned"),
        );
        let matrix = (
            repeat(n, "number-matrix-rows-spanned"),
            repeat(n, "number-matrix-columns-spanned"),
        );
        let mut uncertain_display = false;
        let fallback = if fallback == 0
            && let Some(expr) = &formula
        {
            if let Some(format) = temporal_format(expr) {
                format
            } else {
                // Date subtraction may be a duration and a numeric offset can
                // change a clock into a date. General is unsafe for either.
                uncertain_display = contains_time;
                0
            }
        } else {
            fallback
        };
        if matches!(self.target, FileFormat::Xls | FileFormat::Xlsb)
            && formula.as_ref().is_some_and(|expr| {
                matches!(value, Value::Bool(_))
                    || matches!(expr,
                    Expr::Call(litchi_sheet::formula::Function::Named(name),args)
                        if name=="IF" && args.len()<3)
            })
        {
            // The binary importers can display a recalculated logical result
            // as zero or one rather than its localized boolean label.
            self.rec
                .degraded(Category::NumberFormats, loc, Reason::Approximated)?;
        }
        let fallback = if fallback == 14 && n.attribute((OFFICENS, "date-value")).is_none() {
            styles::format_id(&mut self.book.styles, "mm/dd/yy")
        } else {
            self.formats.clock_format(&mut self.book.styles, fallback)
        };
        // Some Calc engines include midnight for a date-only value,
        // and display only minutes even when the source stores seconds.
        let mut implicit_date = fallback == 14 && n.attribute((OFFICENS, "date-value")).is_some();
        let mut extra_precision = fallback >= 164
            && n.attribute((OFFICENS, "date-value"))
                .and_then(|s| s.split_once('T'))
                .is_some_and(|(_, clock)| !clock.trim_end_matches('Z').ends_with(":00"));
        let explicit = style
            .map(|s| self.formats.xf(s, fallback, self.book, loc, self.rec))
            .transpose()?;
        if let Value::Text(index) = value {
            let base = explicit
                .or(row_xf)
                .or_else(|| {
                    sheet
                        .columns
                        .iter()
                        .find(|b| (b.first..=b.last).contains(&c))
                        .and_then(|b| b.xf)
                })
                .unwrap_or(0);
            self.formats
                .rich_text(n, base, self.book, index, loc, self.rec)?;
        }
        let annotation = child(n, OFFICENS, "annotation")
            .map(|a| -> Result<_> {
                Ok((
                    child(a, DCNS, "creator")
                        .and_then(|n| n.text())
                        .unwrap_or("")
                        .to_owned(),
                    paragraphs(a, &self.formats.styles.expansion)?,
                ))
            })
            .transpose()?;
        let mut anchors = n
            .children()
            .filter(|p| p.has_tag_name((TEXTNS, "p")))
            .flat_map(|p| p.descendants())
            .filter(|a| a.has_tag_name((TEXTNS, "a")));
        let link = anchors
            .next()
            .and_then(|a| a.consumed().copied((XLINKNS, "href")));
        if anchors.next().is_some() {
            self.rec
                .degraded(Category::Hyperlinks, loc, Reason::NotRepresentable)?;
        }
        if !inline
            && matches!(value, Value::Blank)
            && formula.is_none()
            && annotation.is_none()
            && link.is_none()
            && spans == (1, 1)
            && style
                .and_then(|s| self.formats.styles.get("table-cell", s))
                .is_none_or(|n| !n.children().any(|c| c.has_tag_name((STYLENS, "map"))))
        {
            let id = explicit.unwrap_or(0);
            let inherited = row_xf.map_or_else(
                || {
                    let mut start = c;
                    for band in sheet
                        .columns
                        .iter()
                        .filter(|b| b.last >= c && b.first <= range.last_column)
                    {
                        if (start < band.first && id != 0) || band.xf.unwrap_or(0) != id {
                            return false;
                        }
                        start = band.last.saturating_add(1);
                    }
                    start > range.last_column || id == 0
                },
                |row| row == id,
            );
            if inherited {
                return Ok(());
            }
        }
        let cells = u64::from(range.last_row - r + 1) * u64::from(range.last_column - c + 1);
        if inline && matches!(value, Value::Blank) && formula.is_none() && explicit != Some(0) {
            self.formats
                .styles
                .expansion
                .charge(cells.saturating_mul(size_of::<Cell>() as u64), FORMAT)?;
        }
        *self.retained = self.retained.saturating_add(cells);
        let maximum = litchi_odf_common::SemanticLimits::default().max_cached_cells();
        if *self.retained > maximum {
            return Err(Error::read(
                FORMAT,
                litchi_odf_common::Error::Limit {
                    kind: litchi_odf_common::LimitKind::Semantic(
                        litchi_odf_common::SemanticLimitKind::CachedCells,
                    ),
                    observed: *self.retained,
                    maximum,
                },
            ));
        }
        if let Some(b) = &self.rec.options().budget {
            b.consume(litchi_core::Resource::Objects, cells)
                .map_err(Error::Budget)?;
        }
        if cells > 1 {
            let bytes = formula.as_ref().map_or(0, formula_copy_bytes)
                + link.map_or(0, str::len)
                + annotation
                    .as_ref()
                    .map_or(0, |(author, text)| author.len() + text.len());
            self.formats
                .styles
                .expansion
                .charge((bytes as u64).saturating_mul(cells - 1), FORMAT)?;
        }
        let area = |row: u32, column: u32, span: (u32, u32)| {
            Range::new(
                row,
                column,
                row.saturating_add(span.0 - 1)
                    .min(litchi_sheet::formula::MAX_ROW),
                column
                    .saturating_add(span.1 - 1)
                    .min(litchi_sheet::formula::MAX_COLUMN),
            )
        };
        for column in c..=range.last_column {
            let xf = explicit.unwrap_or_else(|| {
                let band = sheet.columns.partition_point(|b| b.last < column);
                let column_xf = sheet.columns.get(band).and_then(|b| b.xf);
                if sheet.protection.protected
                    && let (Some(row), Some(col)) = (row_xf, column_xf)
                    && self.book.styles.cell_xfs[row as usize].locked
                        != self.book.styles.cell_xfs[col as usize].locked
                {
                    // The row already reported the conflicting defaults.
                    // An ambiguous inherited format cannot grant edit access
                    // on a protected binary sheet.
                    if self.target == FileFormat::Xlsb
                        && self.book.styles.cell_xfs[row as usize].locked
                    {
                        return self.formats.with_lock(&mut self.book.styles, col);
                    }
                    return col;
                }
                row_xf.or(column_xf).unwrap_or(0)
            });
            let xf = if explicit.is_none() && fallback != 0 {
                self.formats
                    .with_number_format(&mut self.book.styles, xf, fallback)
            } else {
                xf
            };
            if (extra_precision || implicit_date)
                && self.book.styles.cell_xfs[xf as usize].number_format == fallback
            {
                implicit_date = false;
                self.rec
                    .degraded(Category::NumberFormats, loc, Reason::Approximated)?;
                extra_precision = false;
            }
            if uncertain_display && self.book.styles.cell_xfs[xf as usize].number_format == 0 {
                self.rec
                    .degraded(Category::NumberFormats, loc, Reason::Approximated)?;
                uncertain_display = false;
            }
            // Keep retained trees compact and separate from temporary
            // parser allocations, even for a single-cell run.
            let formula = formula.as_ref().map(|expr| {
                let mut expr = expr.clone();
                shift(&mut expr, 0, column - c);
                Box::new(Formula {
                    expr,
                    kind: if n.copied((TABLENS, "number-matrix-rows-spanned")).is_none()
                        && n.copied((TABLENS, "number-matrix-columns-spanned"))
                            .is_none()
                    {
                        FormulaKind::Normal
                    } else {
                        FormulaKind::Array(area(r, column, matrix))
                    },
                })
            });
            sheet.cells.push(Cell {
                row: r,
                column,
                value: value.clone(),
                formula,
                xf,
            });
        }
        if spans != (1, 1) || link.is_some() || annotation.is_some() {
            for row in r..=range.last_row {
                for column in c..=range.last_column {
                    if spans != (1, 1) {
                        sheet.merges.push(area(row, column, spans));
                    }
                    if let Some(href) = link {
                        let (target, location) = if let Some(fragment) = href.strip_prefix('#') {
                            (None, Some(fragment.to_owned()))
                        } else {
                            (Some(href.to_owned()), None)
                        };
                        sheet.hyperlinks.push(Hyperlink {
                            range: Range::cell(row, column),
                            target,
                            location,
                            display: None,
                            tooltip: None,
                        });
                    }
                    if let Some((author, text)) = &annotation {
                        sheet.comments.push(Comment {
                            row,
                            column,
                            author: author.clone(),
                            text: text.clone(),
                            visible: false,
                        });
                    }
                }
            }
        }
        if let Some(node) = style.and_then(|s| self.formats.styles.get("table-cell", s)) {
            for rule in node.children().filter(|n| n.has_tag_name((STYLENS, "map"))) {
                self.formats
                    .conditional(sheet, self.book, rule, vec![range], loc, self.rec)?;
            }
        }
        self.rec.converted(Category::Cells, cells);
        Ok(())
    }
}

/// Excel built-ins for calls with an unambiguous calendar or clock result.
fn temporal_format(expr: &Expr) -> Option<u16> {
    use litchi_sheet::formula::Function;
    let Expr::Call(Function::Named(name), _) = expr else {
        return None;
    };
    match name.as_str() {
        "DATE" | "TODAY" => Some(14),
        "TIME" => Some(19),
        "NOW" => Some(22),
        _ => None,
    }
}

fn paragraphs(n: Node<'_, '_>, expansion: &Expansion) -> Result<String> {
    n.children()
        .filter(|p| p.has_tag_name((TEXTNS, "p")))
        .map(|p| paragraph(p, expansion, FORMAT))
        .collect::<Result<Vec<_>>>()
        .map(|lines| lines.join("\n"))
}

fn value(
    n: Node<'_, '_>,
    expansion: &Expansion,
    book: &mut Workbook,
    loc: Location,
    rec: &mut Recorder<'_>,
) -> Result<(Value, u16)> {
    let attr = |k| n.copied((OFFICENS, k));
    let ty = n
        .copied((CALCEXTNS, "value-type"))
        .or_else(|| attr("value-type"));
    if ty == n.attribute((OFFICENS, "value-type")) {
        attr("value-type");
    }
    if matches!(
        ty,
        Some("float" | "currency" | "percentage" | "date" | "time" | "boolean")
    ) {
        // Plain paragraph text is the producer's formatted display cache.
        // Keep checking its attributes and any rich-text children separately.
        for p in n
            .children()
            .filter(|p| p.has_tag_name((TEXTNS, "p")) && !p.children().any(|v| v.is_element()))
        {
            p.consumed().text();
        }
    }
    let number = |key| {
        attr(key)
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite())
            .map(Value::Number)
    };
    let (v, fmt) = match ty {
        Some("float") => (number("value"), 0),
        Some("percentage") => (number("value"), 10),
        Some("currency") => {
            let format = if attr("currency").is_none_or(str::is_empty) {
                rec.degraded(Category::NumberFormats, loc, Reason::UnreadableSource)?;
                0
            } else {
                7
            };
            (number("value"), format)
        },
        Some("boolean") => (
            attr("boolean-value").and_then(|s| match s {
                "true" | "1" => Some(Value::Bool(true)),
                "false" | "0" => Some(Value::Bool(false)),
                _ => None,
            }),
            0,
        ),
        Some("date") => {
            let raw = attr("date-value");
            let format = match raw.and_then(|s| s.split_once('T')) {
                None => 14,
                Some((_, clock)) if clock.trim_end_matches('Z').ends_with(":00") => 22,
                Some((_, clock)) => {
                    let fraction = clock
                        .trim_end_matches('Z')
                        .split_once('.')
                        .map_or(0, |(_, s)| s.len());
                    let code = match fraction {
                        0 => "m/d/yy h:mm:ss",
                        1 => "m/d/yy h:mm:ss.0",
                        2 => "m/d/yy h:mm:ss.00",
                        _ => "m/d/yy h:mm:ss.000",
                    };
                    if fraction > 3 {
                        rec.degraded(Category::NumberFormats, loc, Reason::Rounded)?;
                    }
                    styles::format_id(&mut book.styles, code)
                },
            };
            (
                raw.and_then(|s| date_serial(s, book.date1904))
                    .map(Value::Number),
                format,
            )
        },
        Some("time") => (
            attr("time-value")
                .and_then(|s| litchi_odf_common::datatype::Duration::decode(s).ok())
                .map(|d| Value::Number(d.as_seconds_f64() / 86400.0)),
            21,
        ),
        Some("error") => (
            litchi_sheet::formula::ErrorValue::from_text(&paragraphs(n, expansion)?)
                .map(Value::Error),
            0,
        ),
        Some("string") | None => {
            let text = match attr("string-value") {
                Some(s) => s.to_owned(),
                None => paragraphs(n, expansion)?,
            };
            // Calc can store an empty string result as an empty paragraph on
            // a formula cell, even when it omits office:value-type.
            let displayed_formula =
                n.attribute((TABLENS, "formula")).is_some() && child(n, TEXTNS, "p").is_some();
            if ty.is_none() && text.is_empty() && !displayed_formula {
                return Ok((Value::Blank, 0));
            }
            let index = book.strings.len() as u32;
            book.strings.push(RichText::plain(text));
            (Some(Value::Text(index)), 0)
        },
        _ => (None, 0),
    };
    if let Some(v) = v {
        // Before March 1900 the Excel serial that displays the same date
        // differs by one from the ODF serial used in numeric expressions.
        if ty == Some("date") && !book.date1904 && matches!(v, Value::Number(days) if days < 60.0) {
            rec.degraded(Category::Calculation, loc, Reason::NotRepresentable)?;
        }
        Ok((v, fmt))
    } else {
        rec.degraded(Category::Cells, loc, Reason::NotRepresentable)?;
        let text = paragraphs(n, expansion)?;
        let i = book.strings.len() as u32;
        book.strings.push(RichText::plain(text));
        Ok((Value::Text(i), 0))
    }
}

fn date_serial(text: &str, date1904: bool) -> Option<f64> {
    let (date, time) = text
        .split_once('T')
        .map_or((text, None), |(d, t)| (d, Some(t)));
    let date = NaiveDate::parse_from_str(date, "%Y-%m-%d").ok()?;
    let (y, m, d) = if date1904 {
        (1904, 1, 1)
    } else if date < NaiveDate::from_ymd_opt(1900, 3, 1)? {
        (1899, 12, 31)
    } else {
        (1899, 12, 30)
    };
    let days = date
        .signed_duration_since(NaiveDate::from_ymd_opt(y, m, d)?)
        .num_days();
    let time = time
        .map(|s| chrono::NaiveTime::parse_from_str(s.trim_end_matches('Z'), "%H:%M:%S%.f"))
        .transpose()
        .ok()?;
    Some(
        days as f64
            + time.map_or(0., |t| {
                (f64::from(t.num_seconds_from_midnight()) + f64::from(t.nanosecond()) * 1e-9)
                    / 86400.
            }),
    )
}

/// Storage allocated for one cloned formula, including strings inside references and arrays.
fn formula_copy_bytes(expr: &Expr) -> usize {
    use litchi_sheet::formula::{Constant, Function, SheetScope};
    fn scope_bytes(scope: &SheetScope) -> usize {
        match scope {
            SheetScope::Sheet(name) => name.len(),
            SheetScope::Span(first, last) => first.len() + last.len(),
            SheetScope::External { first, last, .. } => {
                first.as_ref().map_or(0, String::len) + last.as_ref().map_or(0, String::len)
            },
            SheetScope::Local | SheetScope::Deleted => 0,
        }
    }
    let mut bytes = size_of::<Formula>() - size_of::<Expr>();
    expr.walk(&mut |node| {
        bytes += size_of::<Expr>()
            + match node {
                Expr::Text(s) | Expr::Structured(s) | Expr::Call(Function::Named(s), _) => s.len(),
                Expr::Name(n) | Expr::Call(Function::Custom(n), _) => {
                    n.name.len() + scope_bytes(&n.scope)
                },
                Expr::Reference(r) => scope_bytes(&r.scope),
                Expr::Array(rows) => {
                    size_of_val(rows.as_slice())
                        + rows
                            .iter()
                            .map(|row| {
                                size_of_val(row.as_slice())
                                    + row
                                        .iter()
                                        .map(|v| match v {
                                            Constant::Text(s) => s.len(),
                                            _ => 0,
                                        })
                                        .sum::<usize>()
                            })
                            .sum::<usize>()
                },
                _ => 0,
            };
    });
    bytes
}

fn shift(expr: &mut Expr, dr: u32, dc: u32) {
    fn apply(e: &mut Expr, dr: u32, dc: u32) {
        match e {
            Expr::Reference(r) => {
                let shift = |c: &mut litchi_sheet::formula::CellRef| {
                    if !c.row_absolute {
                        c.row = c.row.saturating_add(dr)
                    }
                    if !c.column_absolute {
                        c.column = c.column.saturating_add(dc)
                    }
                };
                match &mut r.target {
                    Target::Cell(c) => shift(c),
                    Target::Area(a, b) | Target::Rows(a, b) | Target::Columns(a, b) => {
                        shift(a);
                        shift(b)
                    },
                    Target::Error => {},
                }
            },
            Expr::Unary(_, a) | Expr::Percent(a) | Expr::Paren(a) => apply(a, dr, dc),
            Expr::Binary(_, a, b) => {
                apply(a, dr, dc);
                apply(b, dr, dc)
            },
            Expr::Call(_, args) => args.iter_mut().for_each(|a| apply(a, dr, dc)),
            _ => {},
        }
    }
    if dr != 0 || dc != 0 {
        apply(expr, dr, dc);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Options, convert};
    #[test]
    fn both_workbook_round_trips_keep_values_formulas_and_styles() {
        let mut book = Workbook::default();
        let mut sheet = Sheet::new("Accounts");
        book.styles.cell_xfs.push(Xf {
            number_format: 10,
            ..Default::default()
        });
        book.strings.push(RichText::plain("label"));
        sheet.cells = vec![
            Cell {
                row: 0,
                column: 0,
                value: Value::Number(0.125),
                xf: 1,
                formula: None,
            },
            Cell {
                row: 0,
                column: 1,
                value: Value::Text(0),
                xf: 0,
                formula: None,
            },
            Cell {
                row: 1,
                column: 0,
                value: Value::Number(1.125),
                xf: 0,
                formula: Some(Box::new(Formula {
                    expr: litchi_sheet::formula::text::parse("A1+1").unwrap(),
                    kind: FormulaKind::Normal,
                })),
            },
        ];
        sheet.merges.push(Range::new(0, 1, 0, 2));
        sheet.rows.insert(
            1,
            RowInfo {
                height: Some(340),
                ..Default::default()
            },
        );
        sheet.view.pane = Some(Pane::Frozen {
            rows: 1,
            columns: 1,
            top_row: 1,
            left_column: 1,
        });
        book.sheets.push(sheet);
        let options = Options::new();
        let xlsx = litchi_xlsx::authoring::write(&book, &Default::default()).unwrap();
        let ods = convert(&xlsx, FileFormat::Ods, &options).unwrap().output;
        let xlsx = convert(&ods, FileFormat::Xlsx, &options).unwrap().output;
        let pkg = litchi_xlsx::Package::from_bytes(&xlsx).unwrap();
        let restored = crate::sheet::xlsx::read::read(&pkg, &mut Recorder::new(&options)).unwrap();
        let again = convert(&xlsx, FileFormat::Ods, &options).unwrap().output;
        let again = read(&again, &mut Recorder::new(&options)).unwrap();
        for target in [&restored, &again] {
            let s = &target.sheets[0];
            assert_eq!(s.name, "Accounts");
            assert_eq!(s.cells[0].value, Value::Number(0.125));
            let Value::Text(i) = s.cells[1].value else {
                panic!("expected a string")
            };
            assert_eq!(target.strings[i as usize].text, "label");
            assert_eq!(
                s.cells
                    .iter()
                    .find(|c| (c.row, c.column) == (1, 0))
                    .unwrap()
                    .formula,
                book.sheets[0].cells[2].formula
            );
            assert_eq!(
                target.styles.cell_xfs[s.cells[0].xf as usize].number_format,
                10
            );
            assert_eq!(s.merges, book.sheets[0].merges);
            assert_eq!(s.rows[&1].height, Some(340));
            assert_eq!(s.view.pane, book.sheets[0].view.pane);
        }
    }
    #[test]
    fn xlsb_round_trip_keeps_an_empty_string_formula_result() {
        let opts = Options::new();
        let source = include_bytes!("../../../../../../test-data/odf/ods/grid-padding-package.ods");
        let xlsb = convert(source, FileFormat::Xlsb, &opts).unwrap().output;
        let ods = convert(&xlsb, FileFormat::Ods, &opts).unwrap().output;
        let result = read(&ods, &mut Recorder::new(&opts)).unwrap();
        let cell = result.sheets[0]
            .cells
            .iter()
            .find(|c| (c.row, c.column) == (7, 6))
            .unwrap();
        assert!(cell.formula.is_some());
        let Value::Text(id) = cell.value else {
            panic!("expected the empty string cache")
        };
        assert!(result.strings[id as usize].text.is_empty());
    }
}

#[cfg(test)]
mod source_tests;

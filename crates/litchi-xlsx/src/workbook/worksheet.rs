//! Worksheet-owned semantic reads and relationship projections.
//!
//! The immutable [`super::Worksheet`] handle owns the package boundary.  This
//! module keeps XML parsing and relationship traversal below that facade so
//! callers do not need to discover worksheet parts or duplicate host-side
//! orchestration.  Every operation is read-only and returns the canonical
//! model from its semantic owner module.

use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{PackURI, Part, Relationships};

use super::{Worksheet, WorksheetKind};

pub(super) mod content;
use crate::error::{Result, invalid};

/// One worksheet table together with its physical relationship identity.
///
/// The table model itself remains [`crate::table::Table`]; this wrapper only
/// records the package edge needed to edit or inspect the owning relationship.
#[derive(Clone)]
pub struct TablePart {
    relationship_id: Box<str>,
    part_name: Box<str>,
    table: crate::table::Table,
}

impl std::fmt::Debug for TablePart {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.debug_struct("TablePart").finish_non_exhaustive()
    }
}

impl TablePart {
    /// Relationship ID as stored by the worksheet part.
    #[must_use]
    pub fn relationship_id(&self) -> &str {
        &self.relationship_id
    }

    /// Absolute OPC part name of the table resource.
    #[must_use]
    pub fn part_name(&self) -> &str {
        &self.part_name
    }

    /// Parsed table declaration.
    #[must_use]
    pub fn table(&self) -> &crate::table::Table {
        &self.table
    }
}

/// One array-formula anchor discovered in a worksheet snapshot.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ArrayFormula {
    /// Checked one-based worksheet row of the formula anchor.
    pub row: u32,
    /// Checked one-based worksheet column of the formula anchor.
    pub column: u32,
    /// Formula expression without a leading `=`.
    pub formula: Box<str>,
    /// Inclusive A1 range supplied by the producer, when present.
    pub range: Option<Box<str>>,
}

fn part(sheet: &Worksheet) -> Result<&dyn Part> {
    if sheet.kind() != WorksheetKind::Worksheet {
        return Err(crate::Error::NotWorksheet {
            sheet: sheet.name().to_owned(),
        });
    }
    sheet
        .owner
        .package
        .get_part(&sheet.data.part_uri)
        .map_err(Into::into)
}

/// A worksheet hint for readers interested in borderless gradient data bars.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DataBarMarkup {
    /// No data-bar marker.
    Absent,
    /// Only classic bars or extensions with a border or solid fill.
    Other,
    /// A linked gradient bar may be present.
    Candidate {
        /// Extension ids of the bars that draw negative values in the
        /// positive color, whatever negative color they store.
        same_color: Vec<String>,
    },
}

impl DataBarMarkup {
    pub(crate) fn probe(xml: &[u8]) -> Self {
        // One shared copy: each inlined search costs hundreds of bytes.
        #[inline(never)]
        fn find(text: &[u8], needle: &[u8]) -> Option<usize> {
            memchr::memmem::find(text, needle)
        }
        if find(xml, b"dataBar").is_none() || find(xml, b"conditionalFormatting").is_none() {
            return Self::Absent;
        }
        // Only the extension can supply the negative and axis settings.
        // Look at its opening tags without loading styles or decoding rules.
        let Some(at) = find(xml, b"conditionalFormattings") else {
            return Self::Other;
        };
        // The text after an attribute's name and the opening quote.
        #[inline(never)]
        fn value<'a>(tag: &'a [u8], name: &str) -> Option<&'a [u8]> {
            let rest = &tag[find(tag, name.as_bytes())? + name.len()..];
            let start = rest.iter().position(|b| !b" \t\r\n=\"'".contains(b))?;
            Some(&rest[start..])
        }
        let on = |tag, name| value(tag, name).map(|text| matches!(text[0], b'1' | b't'));
        let xml = &xml[at..];
        let mut same_color = Vec::new();
        let mut candidate = false;
        let mut cursor = 0;
        while let Some(found) = find(&xml[cursor..], b"dataBar") {
            let start = cursor + found;
            cursor = start + b"dataBar".len();
            let open = memchr::memrchr(b'<', &xml[..start]).map_or(0, |n| n + 1);
            // Skip closing tags and the `type` attribute of the rule.
            let prefix = xml[open..start].strip_suffix(b":").unwrap_or(b" ");
            if open != start && prefix.iter().any(|b| b" /\t\r\n".contains(b)) {
                continue;
            }
            let end = memchr::memchr(b'>', &xml[cursor..]).map_or(xml.len(), |n| cursor + n);
            let tag = &xml[cursor..end];
            candidate |= on(tag, "gradient") != Some(false) && on(tag, "border") != Some(true);
            if on(tag, "negativeBarColorSameAsPositive") == Some(true)
                && let Some(rule) = memchr::memmem::rfind(&xml[..start], b"cfRule")
                && let Some(attr) = xml[rule..start].windows(4).position(|w| {
                    matches!(w[0], b' ' | b'\t' | b'\r' | b'\n')
                        && &w[1..3] == b"id"
                        && b"= \t\r\n".contains(&w[3])
                })
                && let Some(id) = value(&xml[rule + attr..start], "id")
            {
                let id = id.split(|b| b"\"'".contains(b)).next().unwrap_or_default();
                same_color.push(String::from_utf8_lossy(id).into_owned());
            }
        }
        if candidate {
            Self::Candidate { same_color }
        } else {
            Self::Other
        }
    }
}

/// Presence hints for worksheet rules outside the cell grid.
#[derive(Debug, Clone, Copy)]
#[non_exhaustive]
pub struct RuleMarkup {
    /// The sheet may contain data validations.
    pub validations: bool,
    /// Print options outside page orientation and margins.
    pub print_options: bool,
    /// Page setup attributes beyond orientation.
    pub page_setup: bool,
    /// Worksheet protection restrictions beyond the master switch and verifier.
    pub restrictions: bool,
}

impl RuleMarkup {
    pub(crate) fn probe(xml: &[u8]) -> Self {
        use memchr::memmem;
        // Use only opening tags from the cached worksheet projection.
        #[inline(never)]
        fn extra(xml: &[u8], name: &[u8], known: &[&[u8]]) -> bool {
            let Some(at) = memmem::find(xml, name) else {
                return false;
            };
            let tail = &xml[at + name.len()..];
            let Some(end) = memchr::memchr(b'>', tail) else {
                return true;
            };
            tail[..end].split(u8::is_ascii_whitespace).any(|a| {
                a.split(|&b| b == b'=')
                    .next()
                    .is_some_and(|key| !key.is_empty() && key != b"/" && !known.contains(&key))
            })
        }
        Self {
            print_options: extra(xml, b"printOptions", &[]),
            page_setup: extra(
                xml,
                b"pageSetup",
                &[b"orientation", b"fitToWidth", b"fitToHeight"],
            ),
            restrictions: extra(
                xml,
                b"sheetProtection",
                &[
                    b"sheet",
                    b"password",
                    b"algorithmName",
                    b"hashValue",
                    b"saltValue",
                    b"spinCount",
                    b"formatCells",
                    b"insertRows",
                    b"sort",
                    b"autoFilter",
                ],
            ),
            validations: memmem::find(xml, b"dataValidation").is_some(),
        }
    }
}

impl Worksheet {
    /// Inspect worksheet rule markup without parsing rules or loading styles.
    pub fn rule_markup(&self) -> Result<RuleMarkup> {
        Ok(RuleMarkup::probe(xml(self)?))
    }

    /// Check for classic and extended data bars without loading styles.
    pub fn data_bar_markup(&self) -> Result<DataBarMarkup> {
        Ok(DataBarMarkup::probe(xml(self)?))
    }
}

pub(crate) fn xml(sheet: &Worksheet) -> Result<&[u8]> {
    Ok(part(sheet)?.blob())
}

pub(super) fn has_pivot_tables(rels: &Relationships) -> bool {
    rels.iter()
        .any(|r| matches!(r.reltype(), rt::PIVOT_TABLE | rt::STRICT_PIVOT_TABLE))
}

pub(super) fn has_tables(rels: &Relationships) -> bool {
    rels.iter()
        .any(|rel| matches!(rel.reltype(), rt::TABLE | rt::STRICT_TABLE))
}

fn relationships(sheet: &Worksheet) -> Result<&Relationships> {
    Ok(part(sheet)?.rels())
}

impl Worksheet {
    /// The sole pivot with replay options, if present. Checks the definition
    /// for those options before loading a cache.
    pub fn replay_pivot(&self) -> Result<Option<crate::pivot::Report>> {
        use crate::pivot::reader::reports;
        let pkg = &self.owner.package;
        let names = reports::table_names(pkg.get_part(self.part_uri())?.rels())?;
        let [uri] = names.as_slice() else {
            return Ok(None);
        };
        if !reports::candidate(pkg.get_part(uri)?.blob(), relationships(self)?) {
            return Ok(None);
        }
        reports::eager(pkg, uri, self.name(), &Default::default()).map(Some)
    }

    /// The kinds of content this worksheet stores besides its cells, from
    /// its tags and relationships alone.
    ///
    /// # Errors
    /// Returns an error for a sheet without a cell grid.
    pub fn content(&self) -> Result<litchi_sheet::content::Content> {
        Ok(content::probe(xml(self)?, relationships(self)?))
    }

    /// Whether this worksheet has a pivot relationship, without reading any report.
    pub fn has_pivot_tables(&self) -> Result<bool> {
        Ok(has_pivot_tables(relationships(self)?))
    }

    /// Whether the worksheet relates to slicer views, without loading a cache.
    pub fn has_slicers(&self) -> Result<bool> {
        Ok(relationships(self)?
            .iter()
            .any(|r| r.reltype() == crate::slicer_cache::views::SLICERS_RELATIONSHIP_TYPE))
    }

    /// Slicer views with the fields and button counts of their caches.
    pub fn slicer_controls(&self) -> Result<Vec<crate::slicer::Control>> {
        let views = self.slicer_views()?;
        if views.is_empty() {
            return Ok(Vec::new());
        }
        let pkg = &self.owner.package;
        crate::slicer::controls(
            views,
            self.data.native_id,
            pkg.main_document_part()?.rels(),
            relationships(self)?,
            &|uri, visit| {
                let bytes = pkg.get_part(uri)?.blob();
                crate::source_limits::validate_xml_limits(bytes, pkg.read_limits())?;
                visit(bytes)
            },
        )
    }

    /// Whether this worksheet has a table relationship, without parsing any table.
    pub fn has_tables(&self) -> Result<bool> {
        Ok(has_tables(relationships(self)?))
    }

    /// List the worksheet's embedded objects without reading the attached files.
    ///
    /// # Errors
    /// Returns an error if the worksheet or its object metadata cannot be read.
    pub fn attachments(&self) -> Result<Vec<crate::ole_objects::embedded::Attachment>> {
        use crate::ole_objects::embedded;

        let links = relationships(self)?;
        if !embedded::present(links) {
            return Ok(Vec::new());
        }
        embedded::attachments(
            litchi_spreadsheet_drawing::chart::replay::Package::Eager(&self.owner.package),
            links,
            xml(self)?,
        )
    }

    /// Inspect the drawing's relationships without parsing drawing XML or loading images.
    ///
    /// # Errors
    /// Returns an error for a non-grid sheet or an unresolved drawing.
    pub fn drawing_links(&self) -> Result<crate::drawing::DrawingLinks> {
        use crate::drawing::DrawingLinks;
        let Some(uri) = litchi_spreadsheet_drawing::objects::drawing_of(relationships(self)?)?
        else {
            return Ok(DrawingLinks::default());
        };
        let part = self.owner.package.get_part(&uri)?;
        let mut links = DrawingLinks::inspect(part.rels());
        if !links.images && !links.charts {
            links.present = memchr::memmem::find(part.blob(), b"Anchor").is_some();
        }
        Ok(links)
    }

    /// Visit extended charts within the remaining workbook dump budget and return
    /// the total number of chart frames, including those skipped.
    ///
    /// # Errors
    /// Returns an error when the worksheet drawing cannot be read.
    pub fn visit_charts_for_dump(
        &self,
        spent: &mut usize,
        visit: &mut litchi_spreadsheet_drawing::chart::replay::Visitor<'_>,
    ) -> Result<usize> {
        let rels = relationships(self)?;
        Ok(
            litchi_spreadsheet_drawing::chart::replay::Package::Eager(&self.owner.package)
                .visit(rels, true, spent, visit)?,
        )
    }

    /// Visit extended and ordinary charts within the remaining dump budget and return
    /// the total number of chart frames, including those skipped.
    ///
    /// # Errors
    /// Returns an error when the worksheet drawing cannot be read.
    pub fn visit_layouts_for_dump(
        &self,
        spent: &mut usize,
        ordinary: &mut usize,
        visit: &mut litchi_spreadsheet_drawing::chart::replay::Visitor<'_>,
    ) -> Result<usize> {
        let rels = relationships(self)?;
        Ok(
            litchi_spreadsheet_drawing::chart::replay::Package::Eager(&self.owner.package)
                .visit_layouts(rels, spent, ordinary, visit)?,
        )
    }
}

/// Parse the worksheet's direct auto-filter declaration.
pub(crate) fn auto_filter(sheet: &Worksheet) -> Result<Option<crate::auto_filter::Definition>> {
    crate::auto_filter::parse_auto_filter(xml(sheet)?)
}

/// Parse all conditional-formatting containers and associate their differential
/// formats with the workbook styles resource.
pub(crate) fn conditional_formattings(
    sheet: &Worksheet,
) -> Result<Vec<crate::conditional_formatting::Formatting>> {
    let differential_formats =
        sheet
            .owner
            .styles_uri
            .as_ref()
            .map(|uri| {
                sheet.owner.package.get_part(uri).map(|part| {
                    crate::conditional_formatting::parse_differential_formats(part.blob())
                })
            })
            .transpose()?
            .transpose()?
            .unwrap_or_default();
    crate::conditional_formatting::parse_conditional_formattings(
        xml(sheet)?,
        differential_formats.len(),
    )
}

/// Parse worksheet data-validation collections.
pub(crate) fn data_validations(
    sheet: &Worksheet,
) -> Result<Vec<crate::data_validation::Collection>> {
    crate::data_validation::parse_data_validation_collections(xml(sheet)?)
}

/// Parse the worksheet's optional data-consolidation declaration.
pub(crate) fn data_consolidation(
    sheet: &Worksheet,
) -> Result<Option<crate::data_consolidation::DataConsolidation>> {
    crate::data_consolidation::parse_worksheet_data_consolidation(xml(sheet)?)
}

/// Parse core worksheet header/footer settings.
pub(crate) fn header_footer(sheet: &Worksheet) -> Result<Option<crate::header_footer::Settings>> {
    crate::header_footer::parse_worksheet_header_footer(xml(sheet)?)
}

/// Parse direct worksheet hyperlinks and validate their inert relationship
/// projections.
pub(crate) fn hyperlinks(sheet: &Worksheet) -> Result<Vec<crate::hyperlinks::Hyperlink>> {
    let xml = crate::raw::worksheet::encoding::utf8(xml(sheet)?)?;
    crate::hyperlinks::parse(&xml, relationships(sheet)?)
}

/// Parse ignored-error declarations.
pub(crate) fn ignored_errors(
    sheet: &Worksheet,
) -> Result<Option<crate::ignored_errors::IgnoredErrors>> {
    crate::ignored_errors::parse_worksheet_ignored_errors(xml(sheet)?)
}

/// Parse inert worksheet smart-tag annotations.
pub(crate) fn smart_tags(sheet: &Worksheet) -> Result<Option<crate::smart_tags::Collection>> {
    crate::smart_tags::parse(xml(sheet)?)
}

/// Parse the worksheet's named-sheet-view relationship, when present.
pub(crate) fn named_sheet_views(
    sheet: &Worksheet,
) -> Result<Option<crate::named_sheet_view::Views>> {
    crate::named_sheet_view::load_worksheet_named_sheet_views(
        &sheet.owner.package,
        &sheet.data.part_uri,
    )
}

/// Parse worksheet outline properties.
pub(crate) fn outline_properties(
    sheet: &Worksheet,
) -> Result<Option<crate::outline_properties::OutlineProperties>> {
    crate::outline_properties::parse_outline_properties(xml(sheet)?)
}

/// Parse direct worksheet sheet properties, including the fit-to-page flag.
pub(crate) fn sheet_properties(
    sheet: &Worksheet,
) -> Result<Option<crate::sheet::properties::SheetProperties>> {
    crate::sheet::properties::parse_sheet_properties(xml(sheet)?)
}

/// Parse worksheet page margins.
pub(crate) fn page_margins(sheet: &Worksheet) -> Result<Option<crate::page_margins::Margins>> {
    crate::page_margins::parse_page_margins(xml(sheet)?)
}

/// Parse worksheet row and column page breaks.
pub(crate) fn page_breaks(sheet: &Worksheet) -> Result<crate::page_breaks::PageBreaks> {
    // Validate the semantic sheet kind and resolve the current part before
    // consulting the cache. A descendant snapshot can retain the same bytes
    // while changing a workbook relationship to an unsupported sheet kind;
    // cache hits must preserve the historical `NotWorksheet` error.
    let source = part(sheet)?.blob_arc();
    let value = sheet
        .data
        .page_breaks
        .get_or_try_init(source, crate::page_breaks::parse)?;
    Ok(value.as_ref().clone())
}

/// Parse worksheet page setup.
pub(crate) fn page_setup(sheet: &Worksheet) -> Result<Option<crate::page_setup::Setup>> {
    crate::page_setup::parse_worksheet_page_setup(xml(sheet)?)
}

/// Parse worksheet phonetic properties.
pub(crate) fn phonetic_properties(
    sheet: &Worksheet,
) -> Result<Option<crate::phonetic_properties::PhoneticProperties>> {
    crate::phonetic_properties::parse_phonetic_properties(xml(sheet)?)
}

/// Parse worksheet print options.
pub(crate) fn print_options(
    sheet: &Worksheet,
) -> Result<Option<crate::print_options::PrintOptions>> {
    crate::print_options::parse_print_options(xml(sheet)?)
}

/// Parse worksheet what-if scenarios.
pub(crate) fn scenarios(sheet: &Worksheet) -> Result<Option<crate::scenarios::Collection>> {
    crate::scenarios::parse_worksheet_scenarios(xml(sheet)?)
}

/// Parse worksheet-level calculation properties.
pub(crate) fn calculation_properties(
    sheet: &Worksheet,
) -> Result<Option<crate::sheet_calculation_properties::Properties>> {
    crate::sheet_calculation_properties::parse(xml(sheet)?)
}

/// Parse the complete worksheet protection projection.
pub(crate) fn protection(sheet: &Worksheet) -> Result<crate::sheet_protection::Metadata> {
    crate::sheet_protection::parse_protection(xml(sheet)?)
}

/// Parse the worksheet's ordinary sheet-view collection.
pub(crate) fn views(sheet: &Worksheet) -> Result<Option<crate::sheet_view::Collection>> {
    crate::sheet_view::parse_worksheet_views(xml(sheet)?)
}

pub(crate) fn related_names(rels: &Relationships, types: &[&str]) -> Result<Vec<PackURI>> {
    let mut targets = Vec::new();
    for rel in rels.iter().filter(|rel| types.contains(&rel.reltype())) {
        if rel.is_external() {
            return Err(invalid(
                "a worksheet object relationship cannot be external",
            ));
        }
        targets.push((rel.r_id(), rel.target_partname()?));
    }
    targets.sort_unstable_by_key(|(id, _)| *id);
    Ok(targets.into_iter().map(|(_, uri)| uri).collect())
}

impl Worksheet {
    pub(crate) fn pivot_extents(&self) -> Result<Vec<(String, u32)>> {
        self.read_related(
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
            ct::SML_PIVOT_TABLE,
            crate::pivot::reader::reports::extent,
        )
    }

    /// Iterate in worksheet relationship order, loading each view on demand.
    #[doc(hidden)]
    pub fn iter_pivot_reports(
        &self,
        labels: litchi_sheet::pivot::read::LabelBudget,
    ) -> Result<litchi_sheet::pivot::read::Reports<'static, crate::Error>> {
        use crate::pivot::reader::reports;
        let part = self.owner.package.get_part(self.part_uri())?;
        let names = reports::table_names(part.rels())?;
        let sheet = self.clone();
        Ok(litchi_sheet::pivot::read::Reports::new(
            names.len(),
            move |index| reports::eager(&sheet.owner.package, &names[index], sheet.name(), &labels),
        ))
    }
}

pub(crate) fn parse_pivot(xml: &[u8]) -> Result<crate::pivot::PivotTable> {
    parse_pivot_with(xml, &Default::default())
}

pub(super) fn parse_pivot_with(
    xml: &[u8],
    labels: &litchi_sheet::pivot::read::LabelBudget,
) -> Result<crate::pivot::PivotTable> {
    let xml = std::str::from_utf8(xml).map_err(crate::error::malformed)?;
    crate::pivot::reader::parse_pivot_table_definition(xml, labels)?
        .ok_or_else(|| invalid("missing pivotTableDefinition"))
}

pub(super) fn parse_sparklines(xml: &[u8]) -> Result<Vec<crate::sheet::sparklines::Group>> {
    crate::sheet::sparklines::parse_groups(
        std::str::from_utf8(xml).map_err(crate::error::malformed)?,
    )
}

/// Parse every table relationship owned by the worksheet.
pub(crate) fn tables(sheet: &Worksheet) -> Result<Vec<TablePart>> {
    let limits = sheet.owner.package.read_limits();
    collect_tables(relationships(sheet)?, |part_name| {
        let table_part = sheet.owner.package.get_part(part_name)?;
        if table_part.content_type() != ct::SML_TABLE {
            return Err(invalid(format!(
                "worksheet table part '{part_name}' has content type '{}', expected '{}'",
                table_part.content_type(),
                ct::SML_TABLE
            )));
        }
        crate::source_limits::validate_xml_limits(table_part.blob(), limits)?;
        crate::table::parse_table_xml(table_part.blob())
    })
}

/// Load the tables a worksheet's relationships name, in canonical order.
///
/// `load` reads and parses one table part, checking its content type. Both
/// workbook owners share this traversal, so they report the same tables in
/// the same order and refuse the same relationships: sorted by relationship
/// ID, then by part name, because the relationship collection itself is
/// unordered.
pub(crate) fn collect_tables(
    relationships: &Relationships,
    mut load: impl FnMut(&PackURI) -> Result<Option<crate::table::Table>>,
) -> Result<Vec<TablePart>> {
    let mut values = Vec::new();
    for relationship in relationships
        .iter()
        .filter(|relationship| matches!(relationship.reltype(), rt::TABLE | rt::STRICT_TABLE))
    {
        if relationship.is_external() {
            return Err(invalid("worksheet table relationship cannot be external"));
        }
        let part_name = relationship.target_partname()?;
        let table = load(&part_name)?
            .ok_or_else(|| invalid("worksheet table part is missing its table root"))?;
        values.push(TablePart {
            relationship_id: relationship.r_id().into(),
            part_name: part_name.to_string().into_boxed_str(),
            table,
        });
    }
    values.sort_unstable_by(|left, right| {
        left.relationship_id
            .cmp(&right.relationship_id)
            .then_with(|| left.part_name.cmp(&right.part_name))
    });
    Ok(values)
}

/// The table whose display name, or failing that whose name, equals `name`
/// without regard to case.
///
/// Excel compares table names without regard to case. Display names are
/// unique in a workbook and are the names formulas use, so a display-name
/// match wins over a name match.
pub(crate) fn find_table(mut tables: Vec<TablePart>, name: &str) -> Result<Option<TablePart>> {
    let displays = matching_positions(&tables, name, true);
    let positions = if displays.is_empty() {
        matching_positions(&tables, name, false)
    } else {
        displays
    };
    match positions.as_slice() {
        [] => Ok(None),
        [position] => Ok(Some(tables.swap_remove(*position))),
        _ => Err(crate::Error::Ambiguous {
            kind: "table",
            matches: positions.len(),
        }),
    }
}

/// Resolve one display name (preferred), otherwise one internal name.
/// Every sheet is checked so duplicate matches cannot depend on iteration order.
pub(crate) fn find_workbook_table<S>(
    sheets: impl Iterator<Item = S>,
    mut tables_of: impl FnMut(&S) -> Result<Option<Vec<TablePart>>>,
    name: &str,
) -> Result<Option<(S, TablePart)>> {
    let mut display = None;
    let mut fallback = None;
    let mut display_count = 0;
    let mut name_count = 0;
    for sheet in sheets {
        let Some(mut tables) = tables_of(&sheet)? else {
            continue;
        };
        let matches = matching_positions(&tables, name, true);
        if let Some(&position) = matches.first() {
            display_count += matches.len();
            if display.is_none() {
                display = Some((sheet, tables.swap_remove(position)));
            }
        } else {
            let matches = matching_positions(&tables, name, false);
            name_count += matches.len();
            if fallback.is_none() {
                if let Some(&position) = matches.first() {
                    fallback = Some((sheet, tables.swap_remove(position)));
                }
            }
        }
    }
    let matches = if display_count != 0 {
        display_count
    } else {
        name_count
    };
    if matches > 1 {
        return Err(crate::Error::Ambiguous {
            kind: "table",
            matches,
        });
    }
    Ok(display.or(fallback))
}

fn matching_positions(tables: &[TablePart], name: &str, display: bool) -> Vec<usize> {
    tables
        .iter()
        .enumerate()
        .filter_map(|(position, part)| {
            let candidate = if display {
                &part.table.display_name
            } else {
                &part.table.name
            };
            crate::sheet::equivalent(candidate, name).then_some(position)
        })
        .collect()
}

/// Load and validate every query-table part owned by the worksheet.
pub(crate) fn query_tables(sheet: &Worksheet) -> Result<Vec<crate::query_table::Part>> {
    crate::query_table::load_worksheet_query_tables(&sheet.owner.package, &sheet.data.part_uri)
}

/// Load the worksheet's inert `ActiveX` graph.
pub(crate) fn active_x(sheet: &Worksheet) -> Result<crate::active_x::ControlSet> {
    crate::active_x::load_from_worksheet(&sheet.owner.package, &sheet.data.part_uri)
}

/// Load timeline views associated with this worksheet.
pub(crate) fn timelines(sheet: &Worksheet) -> Result<Vec<crate::timeline::Part>> {
    Ok(
        crate::timeline::load_parts(&sheet.owner.package, &sheet.owner.workbook_uri)?
            .into_iter()
            .filter(|part| part.worksheet_part_name == sheet.data.part_uri.as_str())
            .collect(),
    )
}

/// Extract array-formula anchors from the already parsed sparse worksheet store.
pub(crate) fn array_formulas(sheet: &Worksheet) -> Result<Vec<ArrayFormula>> {
    let store = sheet.store()?;
    let mut values = Vec::new();
    for entry in store.entries() {
        let crate::cell::Cell::Formula(formula) = &entry.cell else {
            continue;
        };
        let crate::formula::Kind::Array { range } = formula.kind() else {
            continue;
        };
        values.push(ArrayFormula {
            row: entry.address.row().get(),
            column: entry.address.column().get(),
            formula: formula.text().into(),
            range: range.as_ref().map(|value| value.as_str().into()),
        });
    }
    Ok(values)
}

#[cfg(test)]
mod tests {

    #[test]
    fn empty_snapshot_exposes_typed_worksheet_facades() {
        let workbook = crate::Package::new().expect("minimal workbook");
        let sheet = workbook.active_sheet().expect("active worksheet");

        assert!(
            workbook
                .workbook_protection_metadata()
                .expect("workbook-protection read")
                .is_none()
        );
        assert!(sheet.auto_filter().expect("auto-filter read").is_none());
        assert!(
            sheet
                .conditional_formattings()
                .expect("conditional-formatting read")
                .is_empty()
        );
        assert!(
            sheet
                .data_validations()
                .expect("data-validation read")
                .is_empty()
        );
        assert!(sheet.header_footer().expect("header/footer read").is_none());
        assert!(sheet.views().expect("sheet-view read").is_none());
        assert!(sheet.tables().expect("table read").is_empty());
        assert!(sheet.query_tables().expect("query-table read").is_empty());
        assert!(
            sheet
                .array_formulas()
                .expect("array-formula read")
                .is_empty()
        );
    }
}

#[cfg(test)]
mod table_lookup_tests {
    use super::{TablePart, find_table, find_workbook_table};

    fn part(name: &str, display: &str) -> TablePart {
        let mut table = crate::table::Table::new(1, name, "A1:B3");
        table.display_name = display.into();
        TablePart {
            relationship_id: "rId1".into(),
            part_name: "/xl/tables/table1.xml".into(),
            table,
        }
    }

    #[test]
    fn duplicate_names_refuse_instead_of_selecting_first() {
        assert!(matches!(
            find_table(
                vec![part("one", "Straße"), part("two", "STRASSE")],
                "strasse"
            ),
            Err(crate::Error::Ambiguous { matches: 2, .. })
        ));
        let result =
            find_workbook_table(0..2, |_| Ok(Some(vec![part("one", "Straße")])), "strasse");
        assert!(matches!(
            result,
            Err(crate::Error::Ambiguous { matches: 2, .. })
        ));
        let result =
            find_workbook_table(0..2, |_| Ok(Some(vec![part("Straße", "other")])), "STRASSE");
        assert!(matches!(
            result,
            Err(crate::Error::Ambiguous { matches: 2, .. })
        ));
    }

    #[test]
    fn display_names_take_precedence_over_internal_names() {
        let found = find_table(
            vec![part("chosen", "other"), part("winner", "CHOSEN")],
            "chosen",
        )
        .unwrap()
        .unwrap();
        assert_eq!(found.table.name, "winner");
        let found = find_workbook_table(
            0..3,
            |sheet| {
                Ok(Some(vec![if *sheet == 2 {
                    part("winner", "chosen")
                } else {
                    part("chosen", "other")
                }]))
            },
            "chosen",
        )
        .unwrap()
        .unwrap();
        assert_eq!(found.0, 2);
        assert_eq!(found.1.table.name, "winner");
    }
}

#[cfg(test)]
mod data_bar_tests {
    use super::DataBarMarkup;

    fn probe(prefix: &str, bar: &str) -> DataBarMarkup {
        DataBarMarkup::probe(
            format!(
                "<worksheet><conditionalFormatting/><{prefix}conditionalFormattings>\
                 <{prefix}cfRule type=\"dataBar\" id = '{{1}}'><{prefix}dataBar{bar}>\
                 </{prefix}dataBar></{prefix}cfRule></{prefix}conditionalFormattings></worksheet>"
            )
            .as_bytes(),
        )
    }

    #[test]
    fn opening_tags_decide_with_any_prefix_or_quote() {
        for prefix in ["", "x14:"] {
            let same_color = Vec::new();
            assert_eq!(probe(prefix, ""), DataBarMarkup::Candidate { same_color });
            let same_color = vec!["{1}".to_owned()];
            for flag in [
                " negativeBarColorSameAsPositive=\"1\"",
                " negativeBarColorSameAsPositive = 'true'",
            ] {
                let same_color = same_color.clone();
                assert_eq!(probe(prefix, flag), DataBarMarkup::Candidate { same_color });
            }
            for bar in [" gradient=\"0\"", " border='true'", " gradient='false'"] {
                assert_eq!(probe(prefix, bar), DataBarMarkup::Other);
            }
        }
        let classic = b"<conditionalFormatting><cfRule type='dataBar'/></conditionalFormatting>";
        assert_eq!(DataBarMarkup::probe(classic), DataBarMarkup::Other);
        assert_eq!(DataBarMarkup::probe(b"<sheetData/>"), DataBarMarkup::Absent);
    }
}

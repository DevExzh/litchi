//! Typed workbook state and semantic XLS accessors.
//!
//! This module owns the in-memory workbook model exposed by the crate. BIFF
//! record decoding lives in the sibling codec module, while CFB stream and
//! transaction operations live in the sibling package module.

use crate::cell::Cell;
use crate::defined_names::{BuiltInName, DefinedName};
use crate::error::{Error, Result};
use crate::formula::FormulaContext;
use crate::leniency::{Leniency, ToleranceReport};
use crate::number_format::{DateSystem, ExtendedFormat, Formatting, NumberFormat};
use crate::pivot_table;
use crate::protection;
use crate::records::{BiffVersion, SharedStringProperties};
use crate::sheet_metadata::SheetMetadata;
use crate::source_limits::SourceLimits;
use crate::worksheet::Worksheet;
use litchi_cfb::OleFile;
use litchi_sheet::names::{BuiltinName, NameScope, NameTable};
use std::io::{Read, Seek};
use std::sync::Arc;

/// XLS workbook implementation
#[derive(Debug)]
pub struct Reader<R: Read + Seek> {
    pub(super) ole_file: OleFile<R>,
    /// Physical source limits inherited by every lazy package-stream reader.
    pub(super) source_limits: SourceLimits,
    /// Password-to-open profile selected by the Workbook stream's BIFF
    /// `FILEPASS` record. The parsed bytes may be clear after decryption, but
    /// package publication must retain this source protection state and its
    /// exact mode parameters.
    pub(super) encryption: Option<crate::EncryptionProfile>,
    pub(super) worksheets: Vec<Worksheet>,
    pub(super) worksheet_names: Vec<String>,
    pub(super) sheets: Arc<[SheetMetadata]>,
    /// Shared string table (Arc for zero-copy sharing across worksheets)
    pub(super) shared_strings: Option<Arc<Vec<String>>>,
    /// Sparse rich-text and phonetic properties parallel to `shared_strings`.
    pub(super) shared_string_properties: Option<Arc<Vec<Option<Box<SharedStringProperties>>>>>,
    pub(crate) has_rich_strings: bool,
    pub(super) shared_string_reference_count: u32,
    pub(super) palette: crate::palette::Palette,
    pub(super) fonts: Vec<crate::font::Font>,
    pub(super) biff_version: BiffVersion,
    pub(super) is_1904_date_system: bool,
    pub(super) formula_context: Arc<FormulaContext>,
    pub(super) defined_names: Vec<DefinedName>,
    pub(super) defined_name_records: Vec<DefinedName>,
    pub(super) formatting: Arc<Formatting>,
    pub(super) protection: protection::WorkbookProtection,
    pub(super) calculation: crate::calculation::WorkbookCalculation,
    pub(super) picture_compression: Option<crate::picture_compression::Settings>,
    pub(super) vba_metadata: crate::vba::VbaMetadata,
    pub(super) environment: crate::environment::WorkbookEnvironment,
    pub(super) book_ext: Option<crate::book_ext::BookExt>,
    pub(super) style_extensions: Vec<crate::style_ext::StyleExt>,
    pub(super) cell_styles: Vec<crate::cell_style::CellStyle>,
    pub(super) theme: Option<crate::theme::Theme>,
    pub(super) write_access: Result<Option<crate::access::WriteAccess>>,
    pub(super) table_styles: Option<crate::table_styles::TableStyles>,
    pub(super) shared_string_index: Result<Option<crate::shared_string_index::SharedStringIndex>>,
    pub(super) workbook_view: crate::workbook_view::WorkbookView,
    /// Workbook-wide custom views (`UserBView` records), in record order.
    pub(super) custom_views: Vec<crate::custom_view::WorkbookCustomView>,
    /// Real-time data (RTD) topics (`RealTimeData` records), in record order.
    pub(super) real_time_data: Vec<crate::real_time_data::Record>,
    /// MDX (OLAP cube) metadata from the workbook globals `METADATA` production.
    pub(super) mdx_metadata: crate::mdx_metadata::MdxMetadata,
    /// Published Web pages (`WebPub` records), in record order.
    pub(super) web_publications: Vec<crate::web_pub::WebPub>,
    pub(super) function_groups: Option<crate::function_group::FunctionGroups>,
    pub(super) external_links: crate::external_link::Links,
    pub(super) pivot_caches: Vec<crate::PivotCache>,
    /// `SXStreamID` values in global `PivotCache` ordinal order.
    pub(super) pivot_cache_stream_ids: Vec<u16>,
    pub(super) pivot_cache_sources: Vec<Result<crate::PivotCacheSource>>,
    /// Typed, inert workbook XML maps from the root-level `XML` stream.
    pub(super) xml_map: Option<crate::xml_map::MapInfo>,
    /// Defects repaired while opening. Always empty of opt-in
    /// [`FormattingDefect`] repairs in strict mode; the Excel-compatible
    /// repairs appear under every leniency.
    pub(super) tolerance: ToleranceReport,
}

/// Options for opening a legacy XLS workbook.
///
/// Setters consume the options value and preserve the other selected policies.
/// Passwords are never included in its debug representation.
///
/// ```
/// use litchi_xls::{Leniency, OpenOptions};
/// let options = OpenOptions::new()
///     .password("example-password")
///     .leniency(Leniency::Strict);
/// assert_eq!(options.leniency_value(), Leniency::Strict);
/// assert!(!format!("{options:?}").contains("example-password"));
/// ```
#[derive(Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct OpenOptions<'a> {
    /// Checked physical input and declared-stream policy.
    source_limits: SourceLimits,
    /// Password used for BIFF8 password-to-open encryption.
    password: Option<&'a str>,
    /// How non-structural formatting defects are treated.
    ///
    /// Defaults to [`Leniency::Strict`], which rejects the opt-in
    /// [`crate::FormattingDefect`] deviations from MS-XLS (those
    /// [`crate::FormattingDefect::applies_by_default`] excludes). Set
    /// [`Leniency::TolerateFormattingDefects`] to repair them too;
    /// everything repaired is enumerable through
    /// [`Reader::tolerance_report`]. Set
    /// [`Leniency::TolerateSheetNameDefects`] to keep worksheet names that
    /// break the MS-XLS naming rules (see [`crate::SheetNameDefect`]), or
    /// [`Leniency::TolerateAllDefects`] for both opt-in classes. The
    /// Excel-compatible repairs ([`crate::CellFormatDefect`],
    /// [`crate::EncodingDefect`], ...) are applied under every policy, while
    /// structural defects — record framing, stream grammar, and encryption —
    /// remain hard errors.
    leniency: Leniency,
    /// Explicit compatibility profile for precisely scoped producer quirks.
    ///
    /// The default is [`crate::CompatibilityProfile::Strict`]. Selecting a
    /// profile never relaxes low-level codecs or writer validation, and every
    /// accepted quirk remains available as a typed worksheet diagnostic.
    compatibility_profile: crate::CompatibilityProfile,
    /// Bounds on the external-link records the reader keeps.
    external_link_limits: crate::ExternalLinkLimits,
}

impl<'a> OpenOptions<'a> {
    /// Construct strict options without a password.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            source_limits: SourceLimits::DEFAULT,
            password: None,
            leniency: Leniency::Strict,
            compatibility_profile: crate::CompatibilityProfile::Strict,
            external_link_limits: crate::ExternalLinkLimits::new(),
        }
    }

    /// Select the bounds on the external-link records the reader keeps.
    #[must_use]
    pub const fn external_link_limits(mut self, limits: crate::ExternalLinkLimits) -> Self {
        self.external_link_limits = limits;
        self
    }

    /// The selected external-link bounds.
    #[must_use]
    pub const fn external_link_limits_value(&self) -> crate::ExternalLinkLimits {
        self.external_link_limits
    }

    /// Select checked physical input and declared-stream limits.
    #[must_use]
    pub const fn source_limits(mut self, limits: SourceLimits) -> Self {
        self.source_limits = limits;
        self
    }

    /// Return the selected physical source policy.
    #[must_use]
    pub const fn source_limits_value(&self) -> SourceLimits {
        self.source_limits
    }

    /// Password used for BIFF8 password-to-open encryption.
    #[must_use]
    pub const fn password_value(&self) -> Option<&'a str> {
        self.password
    }

    /// Set the optional BIFF8 password-to-open password.
    pub fn password(mut self, password: impl Into<Option<&'a str>>) -> Self {
        self.password = password.into();
        self
    }

    /// Current formatting-defect policy.
    #[must_use]
    pub const fn leniency_value(&self) -> Leniency {
        self.leniency
    }

    /// Set the formatting-defect policy.
    #[must_use]
    pub const fn leniency(mut self, leniency: Leniency) -> Self {
        self.leniency = leniency;
        self
    }

    /// Current explicit workbook compatibility profile.
    #[must_use]
    pub const fn compatibility_profile_value(&self) -> crate::CompatibilityProfile {
        self.compatibility_profile
    }

    /// Select an explicit, versioned workbook compatibility profile.
    #[must_use]
    pub const fn compatibility_profile(
        mut self,
        compatibility_profile: crate::CompatibilityProfile,
    ) -> Self {
        self.compatibility_profile = compatibility_profile;
        self
    }
}

impl std::fmt::Debug for OpenOptions<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("OpenOptions")
            .field("source_limits", &self.source_limits)
            .field("password", &self.password.map(|_| "[REDACTED]"))
            .field("leniency", &self.leniency)
            .field("compatibility_profile", &self.compatibility_profile)
            .field("external_link_limits", &self.external_link_limits)
            .finish()
    }
}

impl Default for OpenOptions<'_> {
    fn default() -> Self {
        Self::new()
    }
}

impl<R: Read + Seek> Reader<R> {
    pub(crate) fn cf_formula_context(&self) -> &FormulaContext {
        &self.formula_context
    }

    /// Returns whether this source contained a BIFF `FILEPASS` record.
    ///
    /// A successful open may expose decrypted projections, while edits still
    /// need to preserve the source's encrypted protection policy.
    #[must_use]
    pub fn encrypted_source(&self) -> bool {
        self.encryption.is_some()
    }

    /// Returns the password-to-open profile found in this source, if any.
    ///
    /// The profile is retained after decryption so an owning package can
    /// report the original mode and, for CryptoAPI RC4, the original key
    /// length without rescanning the raw Workbook stream.
    #[must_use]
    pub fn encryption(&self) -> Option<crate::EncryptionProfile> {
        self.encryption
    }

    pub(crate) fn shared_strings_shared(&self) -> Arc<Vec<String>> {
        self.shared_strings
            .as_ref()
            .map_or_else(|| Arc::new(Vec::new()), Arc::clone)
    }

    /// The rich-text and phonetic property table exactly as this open built it.
    pub(crate) fn shared_string_properties_shared(
        &self,
    ) -> Option<Arc<Vec<Option<Box<SharedStringProperties>>>>> {
        self.shared_string_properties.as_ref().map(Arc::clone)
    }

    /// Defects repaired while opening this workbook.
    ///
    /// The Excel-compatible repairs ([`crate::CellFormatDefect`],
    /// [`crate::EncodingDefect`], ...) are applied and recorded under every
    /// policy, including [`Leniency::Strict`]; the opt-in
    /// [`crate::FormattingDefect`] classes and [`crate::SheetNameDefect`] repairs
    /// appear only under the [`Leniency`] variant that enables them. See
    /// [`crate::Defect`] for the closed set of defects that can appear and
    /// the substitute value each one produced.
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }

    /// Borrows the reader the workbook's compound file was parsed from.
    ///
    /// For an in-memory workbook this is the cursor over the exact source
    /// bytes, which an editor such as [`crate::cell_values::Snapshot`] can be
    /// opened from without reading the source again.
    ///
    /// The reader of an Excel 4.0 or Excel 5.0/95 package
    /// ([`crate::Package::legacy_version`]) is parsed from the internal
    /// Excel 97-2003 copy the file is translated into, so this cursor holds
    /// that copy, not the source; [`crate::Package::source_bytes`] returns
    /// the original bytes.
    pub fn get_ref(&self) -> &R {
        self.ole_file.get_ref()
    }

    /// Optional `ExtSST` shared-string lookup index.
    ///
    /// A malformed optional index is reported here without preventing workbook content parsing.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn shared_string_index(
        &self,
    ) -> std::result::Result<Option<&crate::shared_string_index::SharedStringIndex>, &Error> {
        match &self.shared_string_index {
            Ok(value) => Ok(value.as_ref()),
            Err(error) => Err(error),
        }
    }

    /// Workbook window state and stable sheet identifiers.
    pub fn workbook_view(&self) -> &crate::workbook_view::WorkbookView {
        &self.workbook_view
    }

    /// Workbook-wide custom views (`UserBView` records), in record order.
    ///
    /// The views are inert: applying one is a UI operation this reader never
    /// performs.
    pub fn custom_views(&self) -> &[crate::custom_view::WorkbookCustomView] {
        &self.custom_views
    }

    /// Real-time data (RTD) topics declared in the workbook globals, in
    /// record order.
    ///
    /// The topics are inert: this reader never locates, launches, or queries
    /// an RTD server; each entry only reports the topic, the last cached
    /// value, and the subscribed cells.
    pub fn real_time_data(&self) -> &[crate::real_time_data::Record] {
        &self.real_time_data
    }

    /// MDX (OLAP cube) metadata collected from the workbook globals
    /// `METADATA` production; empty when the workbook carries none.
    ///
    /// The metadata is inert: connection names and MDX unique names are stored
    /// verbatim and no OLAP server is ever contacted.
    pub fn mdx_metadata(&self) -> &crate::mdx_metadata::MdxMetadata {
        &self.mdx_metadata
    }

    /// Web pages published from the workbook globals, in record order.
    ///
    /// The records are inert: destination URLs and paths are never opened,
    /// resolved, or fetched.
    pub fn web_publications(&self) -> &[crate::web_pub::WebPub] {
        &self.web_publications
    }

    /// Built-in and custom function categories, when the FNGROUPS collection exists.
    pub fn function_groups(&self) -> Option<&crate::function_group::FunctionGroups> {
        self.function_groups.as_ref()
    }

    /// Inert supporting-book links and cached external cell values.
    pub fn external_links(&self) -> &crate::external_link::Links {
        &self.external_links
    }

    /// Parsed workbook `PivotCache` streams ordered by their one-based stream ID.
    pub fn pivot_caches(&self) -> &[crate::PivotCache] {
        &self.pivot_caches
    }

    /// Global `PivotCache` ordinal-to-storage-stream map from `SXStreamID` records.
    pub fn pivot_cache_stream_ids(&self) -> &[u16] {
        &self.pivot_cache_stream_ids
    }

    /// The source descriptor at a view's global cache index. An absent index
    /// returns `Ok(None)`. External references are inert metadata.
    ///
    /// # Errors
    ///
    /// Returns the source decoding error for a malformed SXVS or DREF.
    pub fn pivot_cache_source(
        &self,
        index: u16,
    ) -> std::result::Result<Option<&crate::PivotCacheSource>, &Error> {
        self.pivot_cache_sources
            .get(usize::from(index))
            .map(Result::as_ref)
            .transpose()
    }

    /// The workbook's optional legacy XML-map definition.
    ///
    /// Schemas and data-binding children are inert metadata. No schema is
    /// resolved, no bound file is opened, and no mapped cell is imported or
    /// exported by this accessor.
    pub fn xml_map(&self) -> Option<&crate::xml_map::MapInfo> {
        self.xml_map.as_ref()
    }

    /// Resolves a worksheet `PivotTable`'s global cache link.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn pivot_cache_for_table(
        &self,
        table: &pivot_table::PivotTable,
    ) -> Result<&crate::PivotCache> {
        let stream_id = *self
            .pivot_cache_stream_ids
            .get(usize::from(table.cache_index()))
            .ok_or_else(|| Error::InvalidRecord {
                record_type: pivot_table::SXVIEW_TYPE,
                message: "PivotTable global cache index is out of range".to_string(),
            })?;
        self.pivot_caches
            .iter()
            .find(|cache| cache.stream_id() == stream_id)
            .ok_or_else(|| Error::InvalidRecord {
                record_type: pivot_table::SXVIEW_TYPE,
                message: "PivotTable SXStreamID has no matching cache storage".to_string(),
            })
    }

    /// Parsed `PivotTables` on one worksheet.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn worksheet_pivot_tables(&self, index: usize) -> Result<&[pivot_table::PivotTable]> {
        Ok(self.xls_worksheet(index)?.pivot_tables())
    }

    /// Access the typed `Worksheet` at the given index.
    ///
    /// This provides access to XLS-specific data (protection, comments,
    /// autofilter, pivot tables) that is not exposed through the generic
    /// `WorkbookTrait` / `Worksheet` trait.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn xls_worksheet(&self, index: usize) -> Result<&Worksheet> {
        self.worksheets
            .get(index)
            .ok_or_else(|| Error::WorksheetNotFound(format!("Sheet index {index}")))
    }

    /// All workbook sheet directory entries in tab order.
    pub fn sheets(&self) -> &[SheetMetadata] {
        &self.sheets
    }

    /// Share the parsed tab catalog with package projections without cloning
    /// its names. The reader owns this immutable allocation after parsing.
    pub(crate) fn shared_sheets(&self) -> Arc<[SheetMetadata]> {
        Arc::clone(&self.sheets)
    }

    /// Sheet directory entry at a workbook tab index.
    pub fn sheet(&self, index: usize) -> Option<&SheetMetadata> {
        self.sheets.get(index)
    }

    /// Case-insensitive sheet directory lookup.
    pub fn sheet_by_name(&self, name: &str) -> Option<&SheetMetadata> {
        self.sheets
            .iter()
            .find(|sheet| crate::sheet_name::equivalent(sheet.name(), name))
    }

    /// Total number of cell references represented by the workbook SST.
    pub fn shared_string_reference_count(&self) -> u32 {
        self.shared_string_reference_count
    }

    pub fn formatting(&self) -> &Formatting {
        &self.formatting
    }

    pub fn date_system(&self) -> DateSystem {
        self.formatting.date_system()
    }

    pub fn protection(&self) -> &protection::WorkbookProtection {
        &self.protection
    }

    pub fn calculation(&self) -> &crate::calculation::WorkbookCalculation {
        &self.calculation
    }

    /// Workbook-global `CompressPictures` recommendation, when present.
    pub fn picture_compression(&self) -> Option<&crate::picture_compression::Settings> {
        self.picture_compression.as_ref()
    }

    pub fn environment(&self) -> &crate::environment::WorkbookEnvironment {
        &self.environment
    }

    /// Workbook extension flags from the `BookExt` record, when present.
    pub fn book_ext(&self) -> Option<&crate::book_ext::BookExt> {
        self.book_ext.as_ref()
    }

    /// Cell-style extensions from `StyleExt` records, in record order.
    pub fn style_extensions(&self) -> &[crate::style_ext::StyleExt] {
        &self.style_extensions
    }

    /// Named cell styles from `Style` records, in record order.
    #[must_use]
    pub fn cell_styles(&self) -> &[crate::cell_style::CellStyle] {
        &self.cell_styles
    }

    /// The document theme from the `Theme` record, when present.
    pub fn theme(&self) -> Option<&crate::theme::Theme> {
        self.theme.as_ref()
    }

    /// Strictly access the user recorded as last creating, opening, or modifying the workbook.
    ///
    /// Noncanonical legacy producer variants are deferred until this metadata is requested.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn write_access(&self) -> Result<Option<&crate::access::WriteAccess>> {
        match &self.write_access {
            Ok(value) => Ok(value.as_ref()),
            Err(error) => Err(Error::InvalidRecord {
                record_type: crate::access::WRITE_ACCESS_RECORD_TYPE,
                message: format!("invalid WriteAccess metadata: {error}"),
            }),
        }
    }

    /// Default table and `PivotTable` style catalog, when present.
    pub fn table_styles(&self) -> Option<&crate::table_styles::TableStyles> {
        self.table_styles.as_ref()
    }

    pub fn number_formats(&self) -> &[NumberFormat] {
        self.formatting.number_formats()
    }

    pub fn extended_formats(&self) -> &[ExtendedFormat] {
        self.formatting.extended_formats()
    }

    /// Global differential formats referenced by custom table-style elements.
    pub fn differential_formats(&self) -> &[crate::differential_format::DifferentialFormat] {
        self.formatting.differential_formats()
    }

    pub fn differential_format(
        &self,
        id: crate::table_styles::DifferentialFormatId,
    ) -> Option<&crate::differential_format::DifferentialFormat> {
        self.formatting.differential_format(id)
    }

    /// Resolves an XF's effective property families through its parent `StyleXF`.
    pub fn effective_extended_format(
        &self,
        index: u16,
    ) -> Option<crate::number_format::EffectiveExtendedFormat<'_>> {
        self.formatting.effective_extended_format(index)
    }

    /// Workbook color palette, using BIFF8 defaults when no `Palette` record exists.
    pub fn palette(&self) -> &crate::palette::Palette {
        &self.palette
    }

    /// Font records in physical workbook order.
    pub fn fonts(&self) -> &[crate::font::Font] {
        &self.fonts
    }

    /// Resolve a BIFF8 logical font index. Index 4 is reserved and returns `None`.
    pub fn font(&self, index: u16) -> Option<&crate::font::Font> {
        self.fonts.iter().find(|font| font.index() == index)
    }

    /// Resolve a font's color through the workbook palette.
    pub fn font_color(&self, index: u16) -> Option<crate::palette::Color> {
        self.font(index)
            .and_then(|font| self.palette.color(font.color_index()))
    }

    /// Resolves the global Font record referenced by an XF record.
    pub fn extended_format_font(&self, format: &ExtendedFormat) -> Option<&crate::font::Font> {
        self.font(format.font_index())
    }

    /// Rich-text and phonetic properties for a shared-string index.
    ///
    /// Returns `None` for an out-of-range index and for an ordinary string
    /// without either optional BIFF8 payload.
    pub fn shared_string_properties(&self, index: u32) -> Option<&SharedStringProperties> {
        self.shared_string_properties
            .as_ref()?
            .get(index as usize)?
            .as_deref()
    }

    /// Rich-text and phonetic properties for a cell backed by `LabelSst`.
    pub fn shared_string_properties_for_cell(
        &self,
        cell: &Cell,
    ) -> Option<&SharedStringProperties> {
        self.shared_string_properties(cell.shared_string_index()?)
    }

    /// Non-macro internal defined names in `Lbl` record order.
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.defined_names
    }

    /// Every internal `Lbl`, including inert macro and procedure metadata.
    pub fn defined_name_records(&self) -> &[DefinedName] {
        &self.defined_name_records
    }

    /// The built-in `_FilterDatabase` defined name scoped to a zero-based
    /// sheet index, if present.
    ///
    /// Its rendered formula describes the `AutoFilter` cell range.
    pub fn filter_database_name(&self, sheet_index: usize) -> Option<&DefinedName> {
        let table = NameTable::biff_catalog(
            self.defined_names
                .iter()
                .enumerate()
                .rev()
                .map(|(i, n)| n.binding(i)),
        );
        let selected = table.builtin(BuiltinName::FilterDatabase, NameScope::Sheet(sheet_index))?;
        self.defined_names.iter().rev().nth(selected.ordinal)
    }

    fn name_table(&self) -> NameTable {
        NameTable::biff_catalog(self.defined_names.iter().enumerate().map(|(i, n)| {
            let mut binding = n.binding(i);
            binding.spelling = crate::sheet_name::key(&binding.spelling);
            binding
        }))
    }

    /// Case-insensitive name lookup with sheet-local-before-workbook precedence.
    /// Duplicate definitions use the last matching `Lbl` record.
    pub fn defined_name(&self, name: &str, sheet_index: Option<usize>) -> Option<&DefinedName> {
        let table = self.name_table();
        let index = table
            .lookup_biff(
                &crate::sheet_name::key(name),
                NameScope::from_sheet(sheet_index),
                true,
            )?
            .ordinal;
        self.defined_names.get(index)
    }

    /// Built-in print area for a worksheet, if present.
    pub fn print_area(&self, sheet_index: usize) -> Option<&DefinedName> {
        self.built_in_sheet_name(sheet_index, BuiltInName::PrintArea)
    }

    /// Built-in print-title rows/columns for a worksheet, if present.
    pub fn print_titles(&self, sheet_index: usize) -> Option<&DefinedName> {
        self.built_in_sheet_name(sheet_index, BuiltInName::PrintTitles)
    }

    fn built_in_sheet_name(
        &self,
        sheet_index: usize,
        built_in: BuiltInName,
    ) -> Option<&DefinedName> {
        let builtin = BuiltinName::from_name(built_in.canonical_name())?;
        let index = self
            .name_table()
            .builtin(builtin, NameScope::Sheet(sheet_index))?
            .ordinal;
        self.defined_names.get(index)
    }

    /// Return the parsed worksheet index selected by the primary BIFF8
    /// `Window1` record.
    ///
    /// `Window1.active_sheet_index` addresses the complete `BoundSheet8`
    /// directory, which may also contain chart, macro, or module tabs. The
    /// generic workbook trait indexes only parsed worksheets, so resolve the
    /// tab through `SheetMetadata` before exposing it there.
    fn active_worksheet_position(&self) -> Option<usize> {
        let tab_index = usize::from(self.workbook_view.primary_window()?.active_sheet_index());
        let worksheet_index = self.sheets.get(tab_index)?.parsed_worksheet_index()?;
        self.worksheets
            .get(worksheet_index)
            .map(|_| worksheet_index)
    }
}

impl<R: Read + Seek + std::fmt::Debug + Send + Sync> litchi_core::sheet::WorkbookTrait
    for Reader<R>
{
    type Error = Error;
    /// Worksheets are borrowed from the reader: zero-copy.
    type Worksheet<'a>
        = &'a Worksheet
    where
        Self: 'a;
    type Worksheets<'a>
        = Worksheets<'a>
    where
        Self: 'a;

    fn active_worksheet(&self) -> Result<&Worksheet> {
        if self.worksheets.is_empty() {
            return Err(Error::WorksheetNotFound("No worksheets found".to_string()));
        }
        let index = self.active_worksheet_position().unwrap_or(0);
        Ok(&self.worksheets[index])
    }

    fn worksheet_names(&self) -> &[String] {
        // Return slice reference - zero-copy!
        &self.worksheet_names
    }

    fn worksheet_by_name(&self, name: &str) -> Result<&Worksheet> {
        for worksheet in &self.worksheets {
            if names_equal(litchi_core::sheet::Worksheet::name(worksheet), name) {
                return Ok(worksheet);
            }
        }
        Err(Error::WorksheetNotFound(name.to_string()))
    }

    fn worksheet_by_index(&self, index: usize) -> Result<&Worksheet> {
        if index >= self.worksheets.len() {
            return Err(Error::WorksheetNotFound(format!(
                "Index {index} out of bounds"
            )));
        }
        Ok(&self.worksheets[index])
    }

    fn worksheets(&self) -> Worksheets<'_> {
        Worksheets {
            worksheets: self.worksheets.iter(),
        }
    }

    fn worksheet_count(&self) -> usize {
        self.worksheets.len()
    }

    fn active_sheet_index(&self) -> usize {
        self.active_worksheet_position().unwrap_or(0)
    }

    fn current_country_code(&self) -> Option<u16> {
        Some(self.environment().current_country_code())
    }

    fn is_1904_date_system(&self) -> bool {
        self.is_1904_date_system
    }
}

/// The worksheets of an XLS workbook, in workbook order: the iterator
/// [`WorkbookTrait::worksheets`](litchi_core::sheet::WorkbookTrait::worksheets)
/// returns.
#[derive(Debug, Clone)]
pub struct Worksheets<'a> {
    worksheets: std::slice::Iter<'a, Worksheet>,
}

impl<'a> Iterator for Worksheets<'a> {
    type Item = Result<&'a Worksheet>;

    fn next(&mut self) -> Option<Self::Item> {
        self.worksheets.next().map(Ok)
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        self.worksheets.size_hint()
    }
}

fn names_equal(left: &str, right: &str) -> bool {
    crate::sheet_name::equivalent(left, right)
}

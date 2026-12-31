//! Semantic workbook snapshot and worksheet models.

use std::collections::VecDeque;
use std::collections::{HashMap, HashSet};
use std::convert::Infallible;
use std::mem::size_of;
use std::sync::{Arc, Mutex, OnceLock};

use super::edit::arrays::BatchKeys;
use super::worksheet;
use super::{codec, package};
use litchi_core::Selector as CoreSelector;
use litchi_opc::{OpcPackage, PackURI, Relationships};
use litchi_sheet::{Area, At, Cell as Address, ColumnAt, Rect, RowAt};
use once_cell::sync::OnceCell;

use crate::cell::{Extents, SharedStringLineage, Store, Text};
use crate::error::{Error, Result, invalid};
use crate::leniency::{Leniency, ToleranceReport};
use crate::raw;
use crate::style::StyleLineage;
use crate::style::cell_format::{Format, FormatCache, FormatKey, FormatTable};
use crate::{Cells, Column, Columns, LocalStyle, Row, Rows, Style, Styles};

#[cfg(feature = "encryption")]
use litchi_ooxml_common::package_encryption::PackageEncryption;

/// Semantic selector accepted by [`Workbook::sheet`].
///
/// Names and checked zero-based positions are the ordinary entry points. The
/// uninhabited identity variant reserves room for a future lineage-checked
/// durable selector without exposing native `SpreadsheetML` IDs.
pub type Selector<'a> = litchi_sheet::SheetSelector<'a, Infallible>;

/// Runtime workbook flavor derived from the main-part content type.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Flavor {
    Workbook,
    Template,
    MacroWorkbook,
    MacroTemplate,
}

impl Flavor {
    /// Whether this flavor can contain a VBA project without promotion.
    #[must_use]
    pub const fn allows_macros(self) -> bool {
        matches!(self, Self::MacroWorkbook | Self::MacroTemplate)
    }

    /// Whether opening the file is intended to create a new workbook.
    #[must_use]
    pub const fn is_template(self) -> bool {
        matches!(self, Self::Template | Self::MacroTemplate)
    }
}

/// Workbook date serial system.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum DateSystem {
    Excel1900,
    Excel1904,
}

/// Semantic sheet kind resolved from the workbook relationship.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum WorksheetKind {
    Worksheet,
    Chart,
    Dialog,
    Macro,
    Unknown,
}

/// Worksheet visibility retained without approximating producer extensions.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum Visibility {
    Visible,
    Hidden,
    VeryHidden,
    Unknown(Box<str>),
}

impl Visibility {
    /// Whether Excel displays this sheet tab.
    #[must_use]
    pub const fn is_visible(&self) -> bool {
        matches!(self, Self::Visible)
    }

    /// Whether this tab is hidden by either recognized mechanism.
    #[must_use]
    pub const fn is_hidden(&self) -> bool {
        matches!(self, Self::Hidden | Self::VeryHidden)
    }

    /// Whether Excel omits this tab from its ordinary Unhide dialog.
    #[must_use]
    pub const fn is_very_hidden(&self) -> bool {
        matches!(self, Self::VeryHidden)
    }
}

// Keep larger semantic grids cold in newly published snapshots.
pub(super) const MAX_VALIDATED_STORE_HANDOFF_CELLS: usize = 4_096;
pub(super) const MAX_VALIDATED_STORE_HANDOFF_BYTES: usize = 1_048_576;

#[derive(Debug)]
pub(super) struct SheetData {
    pub(super) position: usize,
    pub(super) name: String,
    pub(super) name_key: Box<str>,
    pub(super) kind: WorksheetKind,
    pub(super) visibility: Visibility,
    pub(super) part_uri: PackURI,
    pub(super) cells: OnceLock<Store>,
    pub(super) has_formulas: OnceLock<bool>,
    inline_runs: OnceCell<InlinePositions>,
    pub(super) scalar_rows: OnceLock<Option<Box<raw::worksheet::scalar::RowIndex>>>,
    pub(super) web_bindings: OnceCell<crate::web::Bindings>,
    /// Exact-source page-break projection identity and bounded cache handle.
    pub(super) page_breaks: Arc<PageBreakProjection>,
    #[allow(
        dead_code,
        reason = "the cached column index supports internal workbook edit planning"
    )]
    pub(super) native_id: u32,
    pub(super) relationship_id: String,
}

impl SheetData {
    pub(super) fn scalar_index(
        &self,
        xml: &[u8],
        owner: &Inner,
    ) -> Option<&raw::worksheet::scalar::RowIndex> {
        self.scalar_rows
            .get_or_init(|| {
                raw::worksheet::scalar::RowIndex::build_checked(xml, |max, style| {
                    max.is_none_or(|max| {
                        owner
                            .shared_strings()
                            .ok()
                            .flatten()
                            .is_some_and(|table| max < table.len())
                            && owner
                                .shared_strings_tolerance
                                .get()
                                .is_some_and(ToleranceReport::is_clean)
                    }) && style.is_none_or(|key| owner.require_style(key).is_ok())
                })
                .filter(|index| index.cells() > MAX_VALIDATED_STORE_HANDOFF_CELLS)
                .map(Box::new)
            })
            .as_deref()
    }
}

const PAGE_BREAK_CACHE_MAX_ENTRIES: usize = 64;
const PAGE_BREAK_CACHE_MAX_WEIGHT: usize = 2 * 1024 * 1024;

#[derive(Debug)]
struct PageBreakCacheEntry {
    source: Arc<Vec<u8>>,
    value: Arc<crate::page_breaks::PageBreaks>,
    weight: usize,
}

#[derive(Debug, Default)]
struct PageBreakCacheState {
    entries: VecDeque<PageBreakCacheEntry>,
    weight: usize,
    hits: usize,
    misses: usize,
}

/// Finite weighted cache for successful worksheet page-break projections.
///
/// The cache is shared by immutable descendants of one workbook lineage, but
/// never grows with the number of snapshots. Exact worksheet blob allocation
/// identity is the invalidation key: publication of changed bytes cannot hit
/// an earlier projection even when the part URI is unchanged.
#[derive(Debug, Default)]
pub(super) struct PageBreakProjectionCache {
    state: Mutex<PageBreakCacheState>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[allow(
    dead_code,
    reason = "cache statistics are consumed by focused projection tests"
)]
pub(super) struct PageBreakCacheStats {
    pub(super) entries: usize,
    pub(super) weight: usize,
    pub(super) hits: usize,
    pub(super) misses: usize,
}

impl PageBreakProjectionCache {
    fn lock(&self) -> std::sync::MutexGuard<'_, PageBreakCacheState> {
        match self.state.lock() {
            Ok(state) => state,
            Err(poisoned) => poisoned.into_inner(),
        }
    }

    fn cached(&self, source: &Arc<Vec<u8>>) -> Option<Arc<crate::page_breaks::PageBreaks>> {
        let mut state = self.lock();
        let index = state
            .entries
            .iter()
            .position(|entry| Arc::ptr_eq(&entry.source, source))?;
        let entry = state.entries.remove(index)?;
        let value = Arc::clone(&entry.value);
        state.entries.push_back(entry);
        Some(value)
    }

    pub(super) fn get_or_try_init(
        &self,
        source: Arc<Vec<u8>>,
        parse: impl FnOnce(&[u8]) -> Result<crate::page_breaks::PageBreaks>,
    ) -> Result<Arc<crate::page_breaks::PageBreaks>> {
        if let Some(value) = self.cached(&source) {
            let mut state = self.lock();
            state.hits = state.hits.saturating_add(1);
            return Ok(value);
        }

        let value = Arc::new(parse(source.as_slice())?);
        let weight = page_break_projection_weight(source.capacity(), &value);
        {
            let mut state = self.lock();
            state.misses = state.misses.saturating_add(1);
            // Another reader may have parsed and published the same source
            // while this reader was outside the mutex. Prefer that canonical
            // value so concurrent misses cannot accumulate duplicate entries
            // for one exact worksheet blob.
            if let Some(index) = state
                .entries
                .iter()
                .position(|entry| Arc::ptr_eq(&entry.source, &source))
            {
                if let Some(entry) = state.entries.remove(index) {
                    let existing = Arc::clone(&entry.value);
                    state.entries.push_back(entry);
                    state.hits = state.hits.saturating_add(1);
                    return Ok(existing);
                }
            }
            if weight <= PAGE_BREAK_CACHE_MAX_WEIGHT {
                while state.entries.len() >= PAGE_BREAK_CACHE_MAX_ENTRIES
                    || state.weight.saturating_add(weight) > PAGE_BREAK_CACHE_MAX_WEIGHT
                {
                    let Some(evicted) = state.entries.pop_front() else {
                        break;
                    };
                    state.weight = state.weight.saturating_sub(evicted.weight);
                }
                state.weight = state.weight.saturating_add(weight);
                state.entries.push_back(PageBreakCacheEntry {
                    source,
                    value: Arc::clone(&value),
                    weight,
                });
            }
        }
        Ok(value)
    }

    #[allow(
        dead_code,
        reason = "cache statistics are consumed by focused projection tests"
    )]
    pub(super) fn stats(&self) -> PageBreakCacheStats {
        let state = self.lock();
        PageBreakCacheStats {
            entries: state.entries.len(),
            weight: state.weight,
            hits: state.hits,
            misses: state.misses,
        }
    }
}

fn page_break_projection_weight(
    source_capacity: usize,
    value: &crate::page_breaks::PageBreaks,
) -> usize {
    let breaks = value
        .horizontal()
        .into_iter()
        .chain(value.vertical())
        .map(crate::page_breaks::Collection::len)
        .sum::<usize>();
    let collections = value.horizontal().into_iter().count() + value.vertical().into_iter().count();
    source_capacity
        .saturating_add(size_of::<Vec<u8>>())
        .saturating_add(size_of::<crate::page_breaks::PageBreaks>())
        .saturating_add(collections.saturating_mul(size_of::<crate::page_breaks::Collection>()))
        .saturating_add(breaks.saturating_mul(size_of::<crate::page_breaks::Break>()))
        .saturating_add(size_of::<PageBreakCacheEntry>())
}

/// Source identity plus the bounded projection cache used by one worksheet
/// handle. This small handle is copied across unchanged snapshots; the
/// parsed value itself lives only in the finite weighted cache above.
#[derive(Debug)]
pub(super) struct PageBreakProjection {
    cache: Arc<PageBreakProjectionCache>,
    source: Arc<Vec<u8>>,
}

impl PageBreakProjection {
    fn new(cache: Arc<PageBreakProjectionCache>, source: Arc<Vec<u8>>) -> Self {
        Self { cache, source }
    }

    #[allow(
        dead_code,
        reason = "cached values are inspected by focused projection tests"
    )]
    pub(super) fn get(&self) -> Option<Arc<crate::page_breaks::PageBreaks>> {
        let mut state = self.cache.lock();
        let index = state
            .entries
            .iter()
            .position(|entry| Arc::ptr_eq(&entry.source, &self.source))?;
        let entry = state.entries.remove(index)?;
        let value = Arc::clone(&entry.value);
        state.entries.push_back(entry);
        Some(value)
    }

    pub(super) fn get_or_try_init(
        &self,
        source: Arc<Vec<u8>>,
        parse: impl FnOnce(&[u8]) -> Result<crate::page_breaks::PageBreaks>,
    ) -> Result<Arc<crate::page_breaks::PageBreaks>> {
        self.cache.get_or_try_init(source, parse)
    }
}

/// A commit-validated worksheet store tied to the exact published part bytes.
pub(super) struct ValidatedWorksheetStore {
    pub(super) uri: PackURI,
    pub(super) content: Arc<Vec<u8>>,
    pub(super) store: Store,
}

/// Carry worksheet projections across an edit only for the exact same
/// XML allocation. The part URI still identifies a sheet after reordering.
fn sheet_caches(
    source: Option<&SheetData>,
    package: &OpcPackage,
    part_uri: &PackURI,
    cache: &Arc<PageBreakProjectionCache>,
) -> Result<(Arc<PageBreakProjection>, OnceLock<bool>)> {
    let blob = package.get_part(part_uri)?.blob_arc();
    if let Some(sheet) = source
        && Arc::ptr_eq(&sheet.page_breaks.source, &blob)
    {
        return Ok((Arc::clone(&sheet.page_breaks), sheet.has_formulas.clone()));
    }
    Ok((
        Arc::new(PageBreakProjection::new(Arc::clone(cache), blob)),
        OnceLock::new(),
    ))
}

/// Compare the public semantic fields of one OPC relationship collection.
///
/// The collection's source-preservation handle is intentionally ignored: it
/// describes how the value was admitted, not the value itself.
fn same_relationships(left: &Relationships, right: &Relationships) -> bool {
    left.base_uri() == right.base_uri()
        && left.source_uri() == right.source_uri()
        && left.len() == right.len()
        && left.iter().all(|relationship| {
            right.get(relationship.r_id()).is_some_and(|candidate| {
                candidate.reltype() == relationship.reltype()
                    && candidate.target_ref() == relationship.target_ref()
                    && candidate.target_mode() == relationship.target_mode()
                    && candidate.base_uri() == relationship.base_uri()
                    && candidate.source_uri() == relationship.source_uri()
            })
        })
}

#[derive(Clone, Copy, Debug)]
pub(super) struct StringCensus {
    pub(super) references: raw::strings::edit::References,
    pub(super) hints_match: bool,
}

/// Share the large, immutable plain-item lookup across appended tables.
/// A bounded suffix keeps a long-lived branch from retaining a chain of
/// old tables. On overflow the next text edit builds a fresh index.
#[derive(Debug, Clone)]
pub(super) struct PlainIndex {
    base: Arc<HashMap<Text, usize>>,
    appended: HashMap<Text, usize>,
}

impl PlainIndex {
    pub(super) fn new(base: HashMap<Text, usize>) -> Self {
        Self {
            base: Arc::new(base),
            appended: HashMap::new(),
        }
    }

    pub(super) fn get(&self, text: &Text) -> Option<&usize> {
        self.base.get(text).or_else(|| self.appended.get(text))
    }

    pub(super) fn extended(&self, added: HashMap<Text, usize>) -> Option<Self> {
        if self.appended.len().saturating_add(added.len()) > 1024 {
            return None;
        }
        let mut next = self.clone();
        next.appended.try_reserve(added.len()).ok()?;
        next.appended.extend(added);
        Some(next)
    }
}

#[derive(Debug)]
pub(crate) struct Inner {
    pub(super) package: OpcPackage,
    #[allow(
        dead_code,
        reason = "the cached row index supports internal workbook edit planning"
    )]
    pub(super) workbook_uri: PackURI,
    pub(super) shared_strings_uri: Option<PackURI>,
    pub(super) shared_strings: OnceLock<Arc<Vec<Text>>>,
    pub(super) plain_shared_strings: OnceCell<PlainIndex>,
    pub(super) string_references: OnceCell<StringCensus>,
    /// Repairs made while the shared-string table was parsed; published
    /// before the table itself (see `crate::leniency`).
    pub(super) shared_strings_tolerance: OnceLock<ToleranceReport>,
    /// Ascending indexes of the shared-string items that carry rich-text
    /// runs, scanned on first use.
    pub(super) rich_shared_strings: OnceLock<RichItems>,
    pub(super) readings: OnceCell<super::readings::Shared>,
    pub(crate) shared_string_lineage: Arc<SharedStringLineage>,
    pub(super) styles_uri: Option<PackURI>,
    pub(super) styles: OnceLock<raw::styles::Catalog>,
    pub(super) task_panes: OnceCell<Option<litchi_ooxml_common::web::Panes>>,
    pub(super) surveys: OnceCell<Box<[crate::survey::Part]>>,
    pub(crate) style_lineage: Arc<StyleLineage>,
    pub(super) flavor: Flavor,
    pub(super) settings: raw::CatalogSettings,
    pub(super) date_system: DateSystem,
    pub(super) active_sheet: Option<usize>,
    pub(super) sheets: Box<[Arc<SheetData>]>,
    /// Sheet positions sorted by their canonical, case-insensitive names.
    ///
    /// `raw::parse_catalog` rejects duplicate canonical names before this
    /// snapshot is built, so the order is a total lookup index rather than a
    /// lossy collision map. Keeping positions (instead of cloning keys into
    /// another map) preserves the existing name-key allocations.
    pub(super) sheet_name_order: Box<[usize]>,
    pub(super) defined_names: Box<[raw::DefinedName]>,
    pub(super) pivot_caches: Box<[raw::PivotCache]>,
    pub(super) external_reference_ids: Box<[String]>,
    pub(super) page_break_cache: Arc<PageBreakProjectionCache>,
    /// Weighted clean-value cache of the parsed format table, shared by the
    /// lineage's descendant snapshots and keyed by the styles payload
    /// allocation.
    pub(super) format_cache: Arc<FormatCache>,
    /// Memo of the chart inventory of the worksheet drawing read last,
    /// shared by the lineage like `format_cache` and keyed by the drawing
    /// payload allocation.
    pub(super) chart_inventories: Arc<crate::chart::edit::InventoryCache>,
    /// Repairs made while the workbook catalog was parsed at open time.
    pub(super) tolerance: ToleranceReport,
    /// Leniency and semantic limits used to reopen derived snapshots.
    pub(super) options: WorkbookOptions,
}

/// The policies an owned workbook snapshot actually needs after ingress.
///
/// Physical source limits live on the validated OPC package, while cache
/// limits and an execution context belong only to a source-backed owner.
/// Keeping those source-owner fields out of every eager snapshot preserves
/// the compact immutable workbook layout without dropping any policy used by
/// owned edits or encrypted output.
#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct WorkbookOptions {
    pub(super) leniency: Leniency,
    pub(super) semantic_limits: crate::SemanticLimits,
}

impl WorkbookOptions {
    fn from_open_options(options: &crate::OpenOptions) -> Self {
        Self {
            leniency: options.leniency,
            semantic_limits: options.semantic_limits,
        }
    }
}

/// The owned, read-only semantic projection of an XLSX [`crate::Package`].
///
/// A projection is cheap to clone and shares the package's immutable state;
/// [`crate::Package::workbook`] produces one. It exposes the workbook catalog,
/// sheet handles, cells, styles and the other semantic reads. Every state
/// verb (open, edit, apply, save) lives on the package.
#[derive(Debug, Clone)]
pub struct Workbook {
    pub(super) inner: Arc<Inner>,
    /// The policies of this snapshot that do not belong to its state;
    /// snapshots derived from it by edits share them.
    ///
    /// The ordinary strict package path keeps this absent and reads its
    /// semantic defaults from `Inner::options`.  An override (or encrypted
    /// provenance) installs the shared policy lazily; this keeps the common
    /// eager open path allocation-free for policy state.
    pub(super) policy: Option<Arc<Policy>>,
}

/// Optional snapshot state shared by clones and inherited by derived packages.
#[derive(Debug, Clone)]
pub(super) struct Policy {
    sort_keys: BatchKeys,
    // A batch by itself installs no persistent limits or provenance.
    pub(super) batch_only: bool,
    semantic_limits: crate::SemanticLimits,
    #[cfg(feature = "encryption")]
    encryption: PackageEncryption,
    // Plain workbooks with default limits retain no encryption data. Inlining
    // the limits in every Inner would charge every ordinary history entry.
    #[cfg(feature = "encryption")]
    encryption_limits: crate::encryption::Limits,
}

impl Workbook {
    /// Validate a clear OPC graph and build its strict projection. The
    /// public ingress is [`crate::Package`]; this raw boundary is internal.
    pub(crate) fn from_package(package: OpcPackage) -> Result<Self> {
        Self::from_package_with_styles(package, None)
    }

    /// [`Self::from_package`] under the ingress policies `options`, which
    /// the projection keeps.
    pub(crate) fn from_package_with_options(
        package: OpcPackage,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        #[cfg(feature = "encryption")]
        if options.encryption_limits != crate::encryption::Limits::DEFAULT {
            return Self::from_package_with_encryption(
                package,
                PackageEncryption::plain(),
                options,
            );
        }
        Self::open_package(package, None, WorkbookOptions::from_open_options(&options))
    }

    /// The semantic budgets of this snapshot.
    pub(crate) fn semantic_limits(&self) -> &crate::SemanticLimits {
        self.policy
            .as_deref()
            .map_or(&self.inner.options.semantic_limits, |policy| {
                &policy.semantic_limits
            })
    }

    fn policy_mut(&mut self) -> &mut Policy {
        Arc::make_mut(self.policy.get_or_insert_with(|| {
            Arc::new(Policy {
                sort_keys: BatchKeys::default(),
                batch_only: true,
                semantic_limits: self.inner.options.semantic_limits,
                #[cfg(feature = "encryption")]
                encryption: PackageEncryption::plain(),
                #[cfg(feature = "encryption")]
                encryption_limits: crate::encryption::Limits::DEFAULT,
            })
        }))
    }

    pub(crate) fn sort_keys(&self) -> BatchKeys {
        self.policy
            .as_ref()
            .map_or_else(BatchKeys::default, |p| p.sort_keys.clone())
    }

    pub(crate) fn set_sort_keys(&mut self, keys: BatchKeys) {
        if !keys.enabled() {
            let Some(policy) = &self.policy else { return };
            if policy.batch_only {
                self.policy = None;
                return;
            }
            if !policy.sort_keys.enabled() {
                return;
            }
        }
        self.policy_mut().sort_keys = keys;
    }

    /// This snapshot under the semantic budgets `limits`; the state is
    /// shared.
    pub(crate) fn with_semantic_limits(&self, limits: crate::SemanticLimits) -> Self {
        let mut snapshot = self.clone();
        let policy = snapshot.policy_mut();
        policy.batch_only = false;
        policy.semantic_limits = limits;
        snapshot
    }

    #[cfg(feature = "encryption")]
    pub(crate) fn encryption_limits(&self) -> crate::encryption::Limits {
        self.policy
            .as_deref()
            .map_or(crate::encryption::Limits::DEFAULT, |policy| {
                policy.encryption_limits
            })
    }

    /// The lineage's memo of worksheet drawing chart inventories.
    pub(crate) fn chart_inventories(&self) -> &crate::chart::edit::InventoryCache {
        &self.inner.chart_inventories
    }

    /// The opt-in repair policy the owning package was opened with.
    #[must_use]
    pub fn leniency(&self) -> Leniency {
        self.inner.options.leniency
    }

    #[cfg(feature = "encryption")]
    pub(crate) fn from_package_with_encryption(
        package: OpcPackage,
        encryption: PackageEncryption,
        options: crate::OpenOptions,
    ) -> Result<Self> {
        let mut workbook =
            Self::open_package(package, None, WorkbookOptions::from_open_options(&options))?;
        workbook.policy = Some(Arc::new(Policy {
            sort_keys: BatchKeys::default(),
            batch_only: false,
            encryption,
            encryption_limits: options.encryption_limits,
            semantic_limits: workbook.semantic_limits().to_owned(),
        }));
        Ok(workbook)
    }

    /// Encryption provenance retained from the owning package.
    #[cfg(feature = "encryption")]
    pub(crate) fn encryption_state(&self) -> PackageEncryption {
        self.policy
            .as_deref()
            .map_or_else(PackageEncryption::plain, |policy| policy.encryption)
    }

    pub(crate) fn from_package_with_styles(
        package: OpcPackage,
        source: Option<&Workbook>,
    ) -> Result<Self> {
        let options = source.map_or_else(WorkbookOptions::default, |source| source.inner.options);
        Self::open_package(package, source, options)
    }

    fn open_package(
        package: OpcPackage,
        source: Option<&Workbook>,
        options: WorkbookOptions,
    ) -> Result<Self> {
        let leniency = options.leniency;
        // The packaging repairs come first (they were made before the
        // workbook part could be read), then the open-time catalog sites;
        // see `crate::leniency`.
        let mut tolerance = ToleranceReport::default();
        tolerance.append_package(package.tolerance_report());
        let (workbook_uri, flavor, catalog, settings, sheet_parts, shared_strings_uri, styles_uri) = {
            let workbook = package.main_document_part()?;
            let flavor = codec::flavor(workbook.content_type()).ok_or_else(|| {
                invalid(format!(
                    "main part '{}' has non-XLSX content type '{}'",
                    workbook.partname(),
                    workbook.content_type()
                ))
            })?;
            let (catalog, settings) = raw::parse_catalog_repairing(
                workbook.blob(),
                &package.read_limits(),
                leniency,
                &mut tolerance,
            )?;
            let sheet_parts = package::validate_sheet_graph(&package, workbook, &catalog.sheets)?;
            let shared_strings_uri = package::validate_shared_strings(&package, workbook)?;
            let styles_uri = package::validate_styles(&package, workbook)?;
            (
                workbook.partname().clone(),
                flavor,
                catalog,
                settings,
                sheet_parts,
                shared_strings_uri,
                styles_uri,
            )
        };

        let active_sheet = if catalog.sheets.is_empty() {
            None
        } else {
            Some(catalog.active_sheet_index)
        };
        let style_lineage = match source {
            Some(source) if package::same_style_table(source, &package, styles_uri.as_ref())? => {
                Arc::clone(&source.inner.style_lineage)
            },
            Some(_) | None => Arc::new(StyleLineage),
        };
        let shared_string_lineage = match source {
            Some(source)
                if package::same_shared_string_table(
                    source,
                    &package,
                    shared_strings_uri.as_ref(),
                )? =>
            {
                Arc::clone(&source.inner.shared_string_lineage)
            },
            Some(_) | None => Arc::new(SharedStringLineage),
        };
        let lineage_page_break_cache = source.map_or_else(
            || Arc::new(PageBreakProjectionCache::default()),
            |source| Arc::clone(&source.inner.page_break_cache),
        );
        let source_sheets: HashMap<_, _> = source
            .into_iter()
            .flat_map(|book| book.inner.sheets.iter())
            .map(|sheet| (&sheet.part_uri, sheet.as_ref()))
            .collect();
        // A descendant reuses the lineage's cache; its allocation key keeps a
        // rewritten styles payload from reusing an earlier table.
        let format_cache = source.map_or_else(
            || Arc::new(FormatCache::new()),
            |source| Arc::clone(&source.inner.format_cache),
        );
        let chart_inventories = source.map_or_else(Arc::default, |source| {
            Arc::clone(&source.inner.chart_inventories)
        });
        let sheets = catalog
            .sheets
            .into_iter()
            .zip(sheet_parts)
            .enumerate()
            .map(|(position, (sheet, part))| {
                let name_key = crate::sheet::key(&sheet.name);
                let part_uri = part.uri;
                let (page_breaks, has_formulas) = sheet_caches(
                    source_sheets.get(&part_uri).copied(),
                    &package,
                    &part_uri,
                    &lineage_page_break_cache,
                )?;
                Ok(Arc::new(SheetData {
                    position,
                    name: sheet.name,
                    name_key,
                    kind: part.kind,
                    visibility: codec::visibility(sheet.visibility),
                    part_uri,
                    cells: OnceLock::new(),
                    has_formulas,
                    inline_runs: OnceCell::new(),
                    scalar_rows: OnceLock::new(),
                    web_bindings: OnceCell::new(),
                    page_breaks,
                    native_id: sheet.sheet_id,
                    relationship_id: sheet.relationship_id,
                }))
            })
            .collect::<Result<Vec<_>>>()?
            .into_boxed_slice();
        let mut sheet_name_order = (0..sheets.len()).collect::<Vec<_>>();
        sheet_name_order.sort_unstable_by(|left, right| {
            sheets[*left]
                .name_key
                .as_ref()
                .cmp(sheets[*right].name_key.as_ref())
                .then_with(|| left.cmp(right))
        });
        let sheet_name_order = sheet_name_order.into_boxed_slice();

        let policy = source
            .and_then(|source| source.policy.as_ref().map(Arc::clone))
            .or_else(|| {
                let semantic_limits = options.semantic_limits;
                (semantic_limits != crate::SemanticLimits::default()).then(|| {
                    Arc::new(Policy {
                        sort_keys: BatchKeys::default(),
                        batch_only: false,
                        semantic_limits,
                        #[cfg(feature = "encryption")]
                        encryption: PackageEncryption::plain(),
                        #[cfg(feature = "encryption")]
                        encryption_limits: crate::encryption::Limits::DEFAULT,
                    })
                })
            });
        Ok(Self {
            inner: Arc::new(Inner {
                package,
                workbook_uri,
                shared_strings_uri,
                shared_strings: OnceLock::new(),
                plain_shared_strings: OnceCell::new(),
                string_references: OnceCell::new(),
                shared_strings_tolerance: OnceLock::new(),
                rich_shared_strings: OnceLock::new(),
                readings: OnceCell::new(),
                shared_string_lineage,
                styles_uri,
                styles: OnceLock::new(),
                task_panes: OnceCell::new(),
                surveys: OnceCell::new(),
                style_lineage,
                flavor,
                settings,
                date_system: if catalog.uses_1904_date_system {
                    DateSystem::Excel1904
                } else {
                    DateSystem::Excel1900
                },
                active_sheet,
                sheets,
                sheet_name_order,
                defined_names: catalog.defined_names.into_boxed_slice(),
                pivot_caches: catalog.pivot_caches.into_boxed_slice(),
                external_reference_ids: catalog.external_reference_ids.into_boxed_slice(),
                page_break_cache: lineage_page_break_cache,
                format_cache,
                chart_inventories,
                tolerance,
                options,
            }),
            policy,
        })
    }

    /// A style or row edit can leave the shared table unchanged. Share
    /// only clean, already materialized values: a repaired table must
    /// still publish its diagnostics lazily on the descendant's first read.
    pub(super) fn reuse_shared_strings(&self, source: &Self) {
        let before = &source.inner;
        if Arc::ptr_eq(
            &self.inner.shared_string_lineage,
            &before.shared_string_lineage,
        ) && let Some(values) = before.shared_strings.get()
            && before
                .shared_strings_tolerance
                .get()
                .is_some_and(ToleranceReport::is_clean)
        {
            let _ = self
                .inner
                .shared_strings_tolerance
                .set(ToleranceReport::default());
            let _ = self.inner.shared_strings.set(values.clone());
            if let Some(index) = before.plain_shared_strings.get() {
                let _ = self.inner.plain_shared_strings.set(index.clone());
            }
        }
    }

    /// Publish commit-time worksheet validation into an otherwise-cold target
    /// snapshot only when every identity boundary remains exact.
    pub(super) fn adopt_validated_worksheet_stores(
        &self,
        source: &Self,
        validated: Vec<ValidatedWorksheetStore>,
    ) -> Result<()> {
        if !Arc::ptr_eq(&self.inner.style_lineage, &source.inner.style_lineage)
            || !Arc::ptr_eq(
                &self.inner.shared_string_lineage,
                &source.inner.shared_string_lineage,
            )
        {
            return Ok(());
        }

        for validated in validated {
            let source_sheet = source
                .inner
                .sheets
                .iter()
                .find(|sheet| sheet.part_uri == validated.uri);
            let target_sheet = self
                .inner
                .sheets
                .iter()
                .find(|sheet| sheet.part_uri == validated.uri);
            let (Some(source_sheet), Some(target_sheet)) = (source_sheet, target_sheet) else {
                continue;
            };
            if source_sheet.kind != WorksheetKind::Worksheet
                || target_sheet.kind != WorksheetKind::Worksheet
            {
                continue;
            }
            let published = self.inner.package.get_part(&validated.uri)?.blob_arc();
            if !Arc::ptr_eq(&published, &validated.content) {
                continue;
            }
            target_sheet
                .cells
                .set(validated.store)
                .map_err(|_| invalid("validated worksheet cache was already initialized"))?;
        }
        Ok(())
    }

    /// Every repair made while reading this workbook so far, in sheet order.
    ///
    /// The report merges the repairs made when the workbook was opened with
    /// those of every worksheet whose cells have been parsed, each stamped
    /// with its sheet position. Worksheets parse lazily, on first cell access;
    /// a worksheet not yet read contributes nothing until it is. An empty
    /// report means everything parsed so far conformed. See
    /// [`crate::leniency`] for the contract.
    #[must_use]
    pub fn tolerance_report(&self) -> ToleranceReport {
        let mut report = self.inner.tolerance.clone();
        if let Some(strings) = self.inner.shared_strings_tolerance.get() {
            report.append(strings);
        }
        for sheet in self.inner.sheets.iter() {
            if let Some(store) = sheet.cells.get() {
                report.append_sheet(store.tolerance_report(), sheet.position);
            }
            if sheet.has_formulas.get().is_some()
                && let Ok(part) = self.inner.package.get_part(&sheet.part_uri)
                && super::edit::arrays::candidate(part.blob())
                && (raw::worksheet::encoding::unsupported(part.blob())
                    || raw::worksheet::encoding::unreadable(part.blob()))
            {
                let mut warning = ToleranceReport::default();
                warning.record(
                    crate::WorksheetDefect::UnsupportedEncoding,
                    crate::leniency::Location::Worksheet,
                );
                report.append_sheet(&warning, sheet.position);
            }
        }
        report
    }

    /// Workbook flavor derived from package content, never its filename.
    #[must_use]
    pub fn flavor(&self) -> Flavor {
        self.inner.flavor
    }

    /// Date serial system used by the workbook.
    #[must_use]
    pub fn date_system(&self) -> DateSystem {
        self.inner.date_system
    }

    /// The zero-based leftmost sheet specified by the primary workbook view.
    pub fn first_sheet(&self) -> Result<Option<u32>> {
        self.inner
            .settings
            .first_sheet
            .as_deref()
            .map(|s| {
                s.parse::<u32>()
                    .map_err(|_| invalid("invalid firstSheet in the workbook view"))
            })
            .transpose()
    }

    /// Whether the workbook requests a full calculation when opened.
    #[must_use]
    pub fn full_calculation_on_load(&self) -> bool {
        self.inner.settings.full_calc_on_load
    }

    /// The explicit calculation mode from the workbook's calculation properties.
    pub fn calculation_mode(&self) -> Result<Option<crate::calculation_properties::Mode>> {
        self.inner
            .settings
            .calc_mode
            .as_deref()
            .map(crate::calculation_properties::Mode::parse)
            .transpose()
    }

    /// Number of logical workbook sheets, including chart and dialog sheets.
    #[must_use]
    pub fn len(&self) -> usize {
        self.inner.sheets.len()
    }

    /// Whether the workbook catalog contains no sheets.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.inner.sheets.is_empty()
    }

    /// Compare two snapshots' native OPC content without serializing either
    /// workbook.
    ///
    /// The comparison walks the package relationship graph and compares every
    /// accepted part's content type, payload bytes, and relationships.  It is
    /// therefore suitable for deciding whether a sequence of immutable edits
    /// returned to its original state (for example `A -> B -> A`) is a logical
    /// no-op.  Derived workbook caches and parser tolerance reports are not
    /// package content and are intentionally excluded.
    ///
    /// # Errors
    ///
    /// Returns the native package error when a deferred payload cannot be
    /// decoded. Packages containing caller-defined OPC part implementations,
    /// or separately opened opaque non-part ZIP members, return an explicit
    /// unsupported error because their behavior or bytes cannot be proved
    /// through the typed OPC graph.
    pub(crate) fn same_content(&self, other: &Self) -> Result<bool> {
        if Arc::ptr_eq(&self.inner, &other.inner) {
            return Ok(true);
        }

        // An equal authorized exact source digest is stronger than the
        // semantic walk below: it includes the complete archive, including
        // ZIP members which the OPC graph does not expose. A differing digest
        // is not enough to prove different logical content because ZIP
        // framing, member order, and archive comments may vary.
        if let (Some(left), Some(right)) = (
            self.inner.package.exact_source_sha256(),
            other.inner.package.exact_source_sha256(),
        ) {
            if left == right {
                return Ok(true);
            }
        }

        let left_package = &self.inner.package;
        let right_package = &other.inner.package;

        // A custom Part can carry behavior that is not represented by its
        // public byte/relationship view. Equality of that view would not be
        // a proof of equality of the package we publish.
        if !left_package.holds_only_built_in_parts() || !right_package.holds_only_built_in_parts() {
            return Err(Error::Unsupported {
                feature: "content comparison of custom OPC parts",
            });
        }

        // Non-part members are deliberately kept opaque by litchi-opc. A
        // difference in their names/reasons proves inequality. Descendants
        // of one immutable source archive retain a shared-owner proof for
        // their bytes; separately opened archives need an explicit refusal
        // because their non-part payloads are outside the typed graph.
        if left_package.non_part_members() != right_package.non_part_members() {
            return Ok(false);
        }
        if !left_package.non_part_members().is_empty()
            && !left_package.shares_source_archive(right_package)
        {
            return Err(Error::Unsupported {
                feature: "content comparison of opaque OPC members",
            });
        }

        if left_package.part_count() != right_package.part_count()
            || !same_relationships(left_package.rels(), right_package.rels())
        {
            return Ok(false);
        }

        let mut changed = Vec::new();
        for left in left_package.iter_parts() {
            let Some(right) = right_package.part_metadata(left.partname()) else {
                return Ok(false);
            };
            if right.partname() != left.partname()
                || right.content_type() != left.content_type()
                || !same_relationships(left.rels(), right.rels())
            {
                return Ok(false);
            }
            if !left.shares_payload_with(&right) {
                changed.push(left.partname());
            }
        }

        // Decoding a payload increases the next edit's snapshot charge.
        // Compare only unshared payloads in stable part-name order.
        changed.sort_unstable_by_key(|name| name.as_str());
        for name in changed {
            if left_package.get_part(name)?.blob() != right_package.get_part(name)?.blob() {
                return Ok(false);
            }
        }

        // Content types and relationship members are package-level
        // publication manifests rather than ordinary OPC parts. Their
        // modeled fields were covered above; retained source bytes are the
        // remaining proof against producer extensions and skipped markup.
        left_package
            .same_retained_publication_manifests(right_package)
            .map_err(Into::into)
    }

    /// Iterate lightweight sheet handles in workbook order.
    #[must_use]
    pub fn sheets(&self) -> impl ExactSizeIterator<Item = Worksheet> + DoubleEndedIterator + '_ {
        self.inner.sheets.iter().cloned().map(|data| Worksheet {
            owner: Arc::clone(&self.inner),
            data,
            policy: self.policy.as_ref().map(Arc::clone),
        })
    }

    /// Look up a sheet by developer-facing name or checked zero-based position.
    pub fn sheet<'a>(&self, selector: impl Into<Selector<'a>>) -> Result<Option<Worksheet>> {
        let data = match selector.into() {
            CoreSelector::Position(position) => self.inner.sheets.get(position.get()).cloned(),
            CoreSelector::Name(name) => {
                let key = crate::sheet::key(&name);
                self.inner
                    .sheet_name_order
                    .binary_search_by(|&position| {
                        self.inner.sheets[position]
                            .name_key
                            .as_ref()
                            .cmp(key.as_ref())
                    })
                    .ok()
                    .and_then(|order| self.inner.sheets.get(self.inner.sheet_name_order[order]))
                    .cloned()
            },
            CoreSelector::Id(never) => match never {},
            _ => return Err(Error::UnsupportedSelector),
        };
        Ok(data.map(|data| Worksheet {
            owner: Arc::clone(&self.inner),
            data,
            policy: self.policy.as_ref().map(Arc::clone),
        }))
    }

    /// Return the active sheet when the workbook contains sheets.
    #[must_use]
    pub fn active_sheet(&self) -> Option<Worksheet> {
        let data = self
            .inner
            .active_sheet
            .and_then(|position| self.inner.sheets.get(position))
            .cloned()?;
        Some(Worksheet {
            owner: Arc::clone(&self.inner),
            data,
            policy: self.policy.as_ref().map(Arc::clone),
        })
    }

    /// Low-level inert defined-name records retained by the catalog parser.
    #[must_use]
    pub fn defined_names(&self) -> &[raw::DefinedName] {
        &self.inner.defined_names
    }

    /// The worksheet table whose display name, or failing that whose name,
    /// equals `name` without regard to case, with the worksheet that owns it.
    ///
    /// Every worksheet is checked for ambiguous matches. A name match is
    /// used only when no worksheet has a display-name match. Worksheets are
    /// searched in workbook order and non-cell sheets are skipped.
    ///
    /// # Errors
    ///
    /// As for [`Worksheet::tables`] on each worksheet searched, or
    /// [`Error::Ambiguous`] when multiple names match.
    pub fn table(&self, name: &str) -> Result<Option<(Worksheet, worksheet::TablePart)>> {
        worksheet::find_workbook_table(
            self.sheets(),
            |sheet| {
                if sheet.kind() == WorksheetKind::Worksheet {
                    sheet.tables().map(Some)
                } else {
                    Ok(None)
                }
            },
            name,
        )
    }

    /// Low-level workbook pivot-cache references.
    #[must_use]
    pub fn pivot_caches(&self) -> &[raw::PivotCache] {
        &self.inner.pivot_caches
    }

    /// Return a semantic handle for one workbook PivotCache.  Cache and field
    /// resolution remains fallible at the typed read boundary; no OPC
    /// relationship or Part identity is accepted here.
    #[must_use]
    pub fn pivot_cache(
        &self,
        selector: impl Into<crate::pivot::PivotCacheSelector>,
    ) -> crate::pivot::PivotCacheHandle {
        crate::pivot::cached_unique_names::workbook_cache(self, selector)
    }

    /// Resolve the typed `pivotTableServerFormats` metadata for one semantic
    /// workbook PivotTable.  XML source ranges and package identities remain
    /// behind the low-level `pivot_table_server_formats_source` method.
    pub fn pivot_table_server_formats<'a>(
        &self,
        selector: impl Into<crate::pivot::PivotTableSelector<'a>>,
    ) -> Result<crate::pivot::PivotTableView> {
        crate::pivot::server_formats::view_workbook(self, selector)
    }

    /// Read the source-bound owner for low-level diagnostics and exact source
    /// patch construction.  Ordinary callers should use
    /// [`Self::pivot_table_server_formats`].
    pub fn pivot_table_server_formats_source<'a>(
        &self,
        selector: impl Into<crate::pivot::PivotTableSelector<'a>>,
    ) -> Result<crate::pivot::server_formats::Snapshot> {
        crate::pivot::server_formats::load(&self.inner.package, selector)
    }

    /// Resolve one semantic PivotTable through the ordinary workbook facade.
    ///
    /// The returned view exposes only typed server-format values.  Source XML,
    /// relationship IDs, and Part names remain behind the source-bound owner.
    pub fn pivot_table<'a>(
        &self,
        selector: impl Into<crate::pivot::PivotTableSelector<'a>>,
    ) -> Result<crate::pivot::PivotTableView> {
        crate::pivot::server_formats::view_workbook(self, selector)
    }

    /// Resolve the typed `pivotTableData` payload for one semantic
    /// non-worksheet PivotTable.  A missing C444 owner is reported as `None`;
    /// malformed or ambiguous owners remain fallible diagnostics.
    pub fn pivot_table_data<'a>(
        &self,
        selector: impl Into<crate::pivot::PivotTableSelector<'a>>,
    ) -> Result<Option<crate::pivot::PivotTableDataView>> {
        crate::pivot::table_data::view_workbook_with_limits(
            self,
            selector,
            &self.semantic_limits().pivot_table_data_value(),
        )
    }

    pub(crate) fn pivot_package(&self) -> &OpcPackage {
        &self.inner.package
    }

    /// The validated OPC graph behind this projection.
    pub(crate) fn opc_package(&self) -> &OpcPackage {
        &self.inner.package
    }

    /// The styles part, when the workbook has one.
    pub(crate) fn styles_part_uri(&self) -> Option<&PackURI> {
        self.inner.styles_uri.as_ref()
    }

    /// The OPC graph behind this projection, moved out when this is its only
    /// owner and cloned (sharing every part payload) otherwise.
    pub(crate) fn into_opc_package(self) -> OpcPackage {
        match Arc::try_unwrap(self.inner) {
            Ok(inner) => inner.package,
            Err(inner) => inner.package.clone(),
        }
    }

    pub(crate) fn adopt_published_package(&self, package: OpcPackage) -> Result<Self> {
        Self::from_package_with_styles(package, Some(self))
    }

    /// Inert external-workbook relationship IDs, for package diagnostics.
    #[must_use]
    pub fn external_reference_ids(&self) -> &[String] {
        &self.inner.external_reference_ids
    }

    /// Read the workbook's source-bound calculation metadata under the
    /// owning package's semantic limits
    /// ([`crate::SemanticLimits::calculation_properties`]).
    pub fn calculation_metadata(&self) -> Result<crate::calculation_properties::Snapshot> {
        crate::calculation_properties::Snapshot::load_with_limits(
            &self.inner.package,
            &self.semantic_limits().calculation_properties_value(),
        )
    }

    /// Persisted Office Add-in task panes, when this package contains them.
    ///
    /// The complete package graph is validated on first access. Later calls
    /// borrow the model retained by this immutable workbook snapshot.
    pub fn task_panes(&self) -> Result<Option<&litchi_ooxml_common::web::Panes>> {
        let panes = self.inner.task_panes.get_or_try_init(|| {
            litchi_ooxml_common::web::load(
                &self.inner.package,
                &litchi_ooxml_common::web::Limits::standard(),
            )
        })?;
        Ok(panes.as_ref())
    }

    /// Table-associated Excel survey metadata, when present.
    ///
    /// Surveys are parsed lazily as inert descriptive data. This API neither
    /// renders survey controls nor evaluates formulas, validates answers, or
    /// submits data to an external service.
    ///
    /// # Errors
    ///
    /// Returns an error when a survey part has an invalid table relationship,
    /// duplicate survey ID, or malformed Survey XML.
    pub fn surveys(&self) -> Result<&[crate::survey::Part]> {
        let values = self.inner.surveys.get_or_try_init(|| {
            crate::survey::load_with_limits(
                &self.inner.package,
                &self.semantic_limits().survey_value(),
            )
            .map(Vec::into_boxed_slice)
        })?;
        Ok(values)
    }

    /// Workbook-level protection metadata, when `workbookProtection` is
    /// present. The values are passive verifier and lock metadata; they do
    /// not enforce an editing policy.
    pub fn workbook_protection_metadata(
        &self,
    ) -> Result<Option<crate::workbook_metadata::protection::Metadata>> {
        let workbook = self.inner.package.get_part(&self.inner.workbook_uri)?;
        crate::workbook_metadata::protection::parse_workbook_protection(workbook.blob())
    }

    /// The workbook's people, the authors and mentions of threaded comments;
    /// `None` without a persons part.
    ///
    /// # Errors
    ///
    /// Returns a typed parse error for a malformed persons part.
    pub fn people(&self) -> Result<Option<crate::threaded_comments::People>> {
        crate::threaded_comments::package::people(&self.inner.package)
    }

    /// Parse the styles part's differential formats, the formats conditional
    /// formatting rules reference by `dxfId`; empty without a styles part.
    ///
    /// # Errors
    ///
    /// Returns a typed parse error for malformed `dxfs` markup.
    pub fn differential_formats(&self) -> Result<Vec<crate::conditional_formatting::Differential>> {
        let Some(uri) = self.inner.styles_uri.as_ref() else {
            return Ok(Vec::new());
        };
        crate::conditional_formatting::parse_differential_formats(
            self.inner.package.get_part(uri)?.blob(),
        )
    }

    /// Shared immutable cell formats in this workbook snapshot.
    pub fn styles(&self) -> Result<Styles> {
        let len = self.inner.style_count()?;
        Ok(Styles::new(Arc::clone(&self.inner), len))
    }

    /// Release the parsed format table retained for [`Style::format`],
    /// unless an active [`crate::style::Format`] still uses it, and return
    /// whether a table was released.
    ///
    /// The table is a clean cached value: releasing it changes no result, and
    /// the next formatting read parses the styles part again. Snapshots
    /// derived from this workbook by edits share the same cache.
    pub fn release_cached_formats(&self) -> bool {
        self.inner.format_cache.trim_clean()
    }

    /// Remove every package signature from a copy of this snapshot; see
    /// [`crate::Package::unsign`].
    pub(crate) fn unsigned(&self) -> Result<Self> {
        self.ensure_mutation_allowed("unsign")?;
        let package = &self.inner.package;
        if !package.is_signed() && !package.requires_signature_edit_policy() {
            return Ok(self.clone());
        }
        let mut package = package.clone();
        package.unsign();
        Self::from_package_with_styles(package, Some(self))
    }

    pub(crate) fn ensure_ordinary_output(&self, operation: &'static str) -> Result<()> {
        #[cfg(feature = "encryption")]
        self.policy.as_deref().map_or_else(
            || Ok(()),
            |policy| {
                policy
                    .encryption
                    .ordinary_output()
                    .map_err(|source| Error::EncryptionPolicy { operation, source })
            },
        )?;
        #[cfg(not(feature = "encryption"))]
        let _ = operation;
        Ok(())
    }

    pub(crate) fn ensure_mutation_allowed(&self, operation: &'static str) -> Result<()> {
        self.ensure_ordinary_output(operation)
    }

    #[cfg(feature = "encryption")]
    pub(crate) fn retained_mode(&self, operation: &'static str) -> Result<crate::encryption::Mode> {
        self.policy
            .as_deref()
            .map_or_else(PackageEncryption::plain, |policy| policy.encryption)
            .require_retained_mode()
            .map_err(|source| Error::EncryptionPolicy { operation, source })
    }
}

/// Lightweight lifetime-free handle to one sheet in a workbook snapshot.
#[derive(Debug, Clone)]
pub struct Worksheet {
    pub(super) owner: Arc<Inner>,
    pub(super) data: Arc<SheetData>,
    /// The owning package's policy, for the form-control read budget
    /// ([`crate::SemanticLimits::form_controls`]); `None` for internal
    /// handles that never read form controls.
    pub(super) policy: Option<Arc<Policy>>,
}

impl Worksheet {
    /// Developer-facing sheet name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.data.name
    }

    /// Checked zero-based workbook position.
    #[must_use]
    pub fn position(&self) -> usize {
        self.data.position
    }

    /// Semantic sheet kind resolved from its relationship.
    #[must_use]
    pub fn kind(&self) -> WorksheetKind {
        self.data.kind
    }

    pub(crate) fn part_uri(&self) -> &PackURI {
        &self.data.part_uri
    }

    /// Retained visibility state.
    #[must_use]
    pub fn visibility(&self) -> &Visibility {
        &self.data.visibility
    }

    /// Whether this is the active sheet in its immutable workbook snapshot.
    #[must_use]
    pub fn is_active(&self) -> bool {
        self.owner.active_sheet == Some(self.data.position)
    }

    /// Whether two handles belong to the same immutable workbook snapshot.
    #[must_use]
    pub fn same_workbook(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.owner, &other.owner)
    }

    /// Parse this worksheet's typed inert hyperlinks.
    pub fn hyperlinks(&self) -> Result<Vec<crate::hyperlinks::Hyperlink>> {
        worksheet::hyperlinks(self)
    }

    /// Read the worksheet's admitted SpreadsheetML form controls.
    pub fn form_controls(&self) -> Result<crate::form_control::FormControlCollection> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: self.data.name.clone(),
            });
        }
        crate::form_control::eager_form_controls_for_sheet_with_limits(
            &self.owner.package,
            &self.data.part_uri,
            self.policy
                .as_ref()
                .map_or_else(
                    || self.owner.options.semantic_limits.form_controls_value(),
                    |policy| policy.semantic_limits.form_controls_value(),
                )
                .unwrap_or_default(),
        )
        .map_err(crate::form_control::owner_to_xlsx)
    }

    /// Parse this worksheet's legacy notes; `None` without a comments part.
    ///
    /// # Errors
    ///
    /// [`Error::NotWorksheet`] for a chart or dialog sheet, and a typed error
    /// for a malformed comments part or relationship.
    pub fn comments(&self) -> Result<Option<crate::workbook::comments::Comments>> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: self.data.name.clone(),
            });
        }
        Ok(crate::workbook::comments::load_from_worksheet(
            &self.owner.package,
            &self.data.part_uri,
        )?
        .map(|part| part.comments))
    }

    /// The place and visibility of each note's box, from the worksheet's VML
    /// drawing. A note without a readable box is absent.
    #[must_use]
    pub fn note_boxes(&self) -> crate::authoring::NoteBoxes {
        crate::authoring::note_boxes(&self.owner.package, &self.data.part_uri)
    }

    /// Read this worksheet's threaded comments; `None` without a
    /// threaded-comments part. Only the worksheet's relationships and that
    /// part are read; authors resolve through [`crate::Workbook::people`].
    pub fn threaded_comments(&self) -> Result<Option<crate::threaded_comments::Comments>> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: self.data.name.clone(),
            });
        }
        crate::threaded_comments::package::comments(&self.owner.package, &self.data.part_uri)
    }

    /// Resolve one form control by checked position or exact authored name.
    pub fn form_control<'a>(
        &self,
        selector: impl Into<crate::form_control::ControlSelector<'a>>,
    ) -> Result<Option<crate::form_control::FormControlView>> {
        Ok(self.form_controls()?.get(selector)?.cloned())
    }

    /// Borrow this worksheet's Office Add-in range bindings.
    ///
    /// Bindings are decoded and validated on first access, then retained by
    /// the immutable sheet snapshot. Non-worksheet handles return a typed
    /// error instead of attempting to interpret another sheet kind as XML.
    pub fn web_bindings(&self) -> Result<&crate::web::Bindings> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: self.data.name.clone(),
            });
        }
        self.data.web_bindings.get_or_try_init(|| {
            let part = self.owner.package.get_part(&self.data.part_uri)?;
            raw::web::read(part.blob(), &self.owner.package.read_limits())
        })
    }

    /// Parse the worksheet's direct auto-filter declaration.
    pub fn auto_filter(&self) -> Result<Option<crate::auto_filter::Definition>> {
        worksheet::auto_filter(self)
    }

    /// Parse all conditional-formatting containers and associate their
    /// differential formats with the workbook style resource.
    pub fn conditional_formattings(
        &self,
    ) -> Result<Vec<crate::conditional_formatting::Formatting>> {
        worksheet::conditional_formattings(self)
    }

    /// Parse worksheet data-validation collections.
    pub fn data_validations(&self) -> Result<Vec<crate::data_validation::Collection>> {
        worksheet::data_validations(self)
    }

    /// Parse the worksheet's optional data-consolidation declaration.
    pub fn data_consolidation(
        &self,
    ) -> Result<Option<crate::data_consolidation::DataConsolidation>> {
        worksheet::data_consolidation(self)
    }

    /// Parse core worksheet header/footer settings.
    pub fn header_footer(&self) -> Result<Option<crate::header_footer::Settings>> {
        worksheet::header_footer(self)
    }

    /// Parse ignored-error declarations.
    pub fn ignored_errors(&self) -> Result<Option<crate::ignored_errors::IgnoredErrors>> {
        worksheet::ignored_errors(self)
    }

    /// Parse this worksheet's inert smart-tag annotations.
    ///
    /// The metadata is never resolved to an action provider or executed.
    pub fn smart_tags(&self) -> Result<Option<crate::smart_tags::Collection>> {
        worksheet::smart_tags(self)
    }

    /// Parse the optional named-sheet-view relationship.
    pub fn named_sheet_views(&self) -> Result<Option<crate::named_sheet_view::Views>> {
        worksheet::named_sheet_views(self)
    }

    /// Parse worksheet outline properties.
    pub fn outline_properties(
        &self,
    ) -> Result<Option<crate::outline_properties::OutlineProperties>> {
        worksheet::outline_properties(self)
    }

    /// Parse direct worksheet properties, including the fit-to-page flag.
    pub fn sheet_properties(&self) -> Result<Option<crate::sheet::properties::SheetProperties>> {
        worksheet::sheet_properties(self)
    }

    /// Parse worksheet page margins.
    pub fn page_margins(&self) -> Result<Option<crate::page_margins::Margins>> {
        worksheet::page_margins(self)
    }

    /// Parse the direct horizontal and vertical worksheet page breaks.
    ///
    /// # Errors
    ///
    /// Returns an error when the worksheet XML or page-break values are
    /// malformed, unsafe, or out of bounds.
    pub fn page_breaks(&self) -> Result<crate::page_breaks::PageBreaks> {
        worksheet::page_breaks(self)
    }

    /// Parse worksheet page setup.
    pub fn page_setup(&self) -> Result<Option<crate::page_setup::Setup>> {
        worksheet::page_setup(self)
    }

    /// Read optional page settings, accepting signed first-page numbers
    /// and reporting ignored zero values. [`Self::page_setup`] remains strict.
    pub fn page_setup_tolerant(
        &self,
    ) -> Result<(
        Option<crate::page_setup::Setup>,
        Vec<crate::page_setup::OptionalPageSetupDefect>,
    )> {
        crate::page_setup::parse_worksheet_page_setup_tolerant(worksheet::xml(self)?)
    }

    /// Parse worksheet phonetic properties.
    pub fn phonetic_properties(
        &self,
    ) -> Result<Option<crate::phonetic_properties::PhoneticProperties>> {
        worksheet::phonetic_properties(self)
    }

    /// Parse worksheet print options.
    pub fn print_options(&self) -> Result<Option<crate::print_options::PrintOptions>> {
        worksheet::print_options(self)
    }

    /// Parse worksheet what-if scenarios.
    pub fn scenarios(&self) -> Result<Option<crate::scenarios::Collection>> {
        worksheet::scenarios(self)
    }

    /// Parse worksheet-level calculation properties.
    pub fn calculation_properties(
        &self,
    ) -> Result<Option<crate::sheet_calculation_properties::Properties>> {
        worksheet::calculation_properties(self)
    }

    /// Read active sheet protection and its original verifier text.
    pub fn protection_details(&self) -> Result<crate::sheet_protection::ProtectionDetails> {
        crate::sheet_protection::details(worksheet::xml(self)?)
    }

    /// Parse the complete worksheet protection projection.
    pub fn protection(&self) -> Result<crate::sheet_protection::Metadata> {
        worksheet::protection(self)
    }

    /// Parse the worksheet's ordinary sheet-view collection.
    pub fn views(&self) -> Result<Option<crate::sheet_view::Collection>> {
        worksheet::views(self)
    }

    /// PivotTable reports with layout, style and cache field names, in relationship order.
    ///
    /// # Errors
    ///
    /// Returns a package, XML or limit error if a report cannot be read.
    pub fn pivot_reports(&self) -> Result<Vec<crate::pivot::Report>> {
        self.iter_pivot_reports(Default::default())?.collect()
    }

    /// PivotTable definitions belonging to this worksheet, in relationship order.
    pub fn pivot_tables(&self) -> Result<Vec<crate::pivot::PivotTable>> {
        use litchi_opc::constants::{content_type as ct, relationship_type as rt};
        let labels = litchi_sheet::pivot::read::LabelBudget::new();
        self.read_related(
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
            ct::SML_PIVOT_TABLE,
            |xml| worksheet::parse_pivot_with(xml, &labels),
        )
    }

    /// Slicers belonging to this worksheet, in relationship and document order.
    pub fn slicer_views(&self) -> Result<Vec<crate::slicer::Slicer>> {
        use crate::slicer_cache::views::{SLICERS_CONTENT_TYPE, SLICERS_RELATIONSHIP_TYPE};
        let parts = self.read_related(
            &[SLICERS_RELATIONSHIP_TYPE],
            SLICERS_CONTENT_TYPE,
            crate::slicer::read_views,
        )?;
        Ok(parts.into_iter().flat_map(|part| part.slicers).collect())
    }

    /// Whether the worksheet holds sparkline groups. A sheet without any
    /// sparkline markup is answered without parsing it.
    pub fn has_sparklines(&self) -> Result<bool> {
        let marked = memchr::memmem::find(worksheet::xml(self)?, b"sparklineGroup").is_some();
        Ok(marked && !self.sparkline_groups()?.is_empty())
    }

    /// Sparkline groups in worksheet order.
    pub fn sparkline_groups(&self) -> Result<Vec<crate::sheet::sparklines::Group>> {
        worksheet::parse_sparklines(worksheet::xml(self)?)
    }

    pub(super) fn read_related<T>(
        &self,
        types: &[&str],
        content_type: &str,
        parse: impl Fn(&[u8]) -> Result<T>,
    ) -> Result<Vec<T>> {
        let part = self.owner.package.get_part(&self.data.part_uri)?;
        worksheet::related_names(part.rels(), types)?
            .into_iter()
            .map(|uri| {
                let part = self.owner.package.get_part(&uri)?;
                if part.content_type() != content_type {
                    return Err(invalid("unexpected worksheet object content type"));
                }
                crate::source_limits::validate_xml_limits(
                    part.blob(),
                    self.owner.package.read_limits(),
                )?;
                parse(part.blob())
            })
            .collect()
    }

    /// Parse every table relationship owned by this worksheet.
    pub fn tables(&self) -> Result<Vec<worksheet::TablePart>> {
        worksheet::tables(self)
    }

    /// The table whose display name, or failing that whose name, equals
    /// `name` without regard to case.
    ///
    /// Display names are unique in a workbook, and table names within a
    /// sheet, both compared without regard to case, so a well-formed
    /// package has at most one match.
    ///
    /// # Errors
    ///
    /// As for [`Self::tables`], or [`Error::Ambiguous`] when multiple names match.
    pub fn table(&self, name: &str) -> Result<Option<worksheet::TablePart>> {
        worksheet::find_table(self.tables()?, name)
    }

    /// Load and validate every query-table part owned by this worksheet.
    pub fn query_tables(&self) -> Result<Vec<crate::query_table::Part>> {
        worksheet::query_tables(self)
    }

    /// Load this worksheet's inert `ActiveX` graph.
    pub fn active_x(&self) -> Result<crate::active_x::ControlSet> {
        worksheet::active_x(self)
    }

    /// Load timeline views associated with this worksheet.
    pub fn timelines(&self) -> Result<Vec<crate::timeline::Part>> {
        worksheet::timelines(self)
    }

    /// Return array-formula anchors without materializing a dense worksheet.
    pub fn array_formulas(&self) -> Result<Vec<worksheet::ArrayFormula>> {
        worksheet::array_formulas(self)
    }

    /// Look up one exact logical cell state by A1 or checked coordinate.
    ///
    /// [`crate::cell::View::Missing`], [`crate::cell::View::Covered`], and a
    /// producer-stored [`crate::Cell`] are distinct without materializing follower
    /// cells for large merged ranges.
    pub fn cell<'a>(&self, at: impl Into<At<'a>>) -> Result<crate::cell::View<'_>> {
        let address = at.into().resolve()?;
        Ok(self.store_for_cell(address)?.view(address))
    }

    /// Exact local style state for a stored cell.
    ///
    /// `None` means no cell record exists. [`LocalStyle::Default`] means the
    /// record exists without an explicit shared-style reference.
    pub fn local_style<'a>(&self, at: impl Into<At<'a>>) -> Result<Option<LocalStyle>> {
        let address = at.into().resolve()?;
        let Some(entry) = self.store()?.entry(address) else {
            return Ok(None);
        };
        entry.style.map_or(Ok(Some(LocalStyle::Default)), |key| {
            self.owner.require_style(key)?;
            Ok(Some(LocalStyle::Shared(Style::from_raw(
                Arc::clone(&self.owner),
                key,
            ))))
        })
    }

    /// Effective shared style for a stored cell.
    ///
    /// Cells without a local style resolve to the base shared format. If the
    /// workbook has no style part, an unstyled cell resolves to `None`.
    pub fn style<'a>(&self, at: impl Into<At<'a>>) -> Result<Option<Style>> {
        let address = at.into().resolve()?;
        let Some(entry) = self.store()?.entry(address) else {
            return Ok(None);
        };
        let key = entry.style.unwrap_or(0);
        if self.owner.style_count()? == 0 {
            return Ok(None);
        }
        self.owner.require_style(key)?;
        Ok(Some(Style::from_raw(Arc::clone(&self.owner), key)))
    }

    /// Whether the stored text at `at` carries rich-text runs: an inline
    /// string with `r` runs, or a shared string whose item has them.
    /// Writing a plain value to such a cell drops the runs' formatting, so
    /// a text search refuses to rewrite it.
    ///
    /// # Errors
    ///
    /// The errors of reading the worksheet's cell store or the
    /// shared-string part.
    pub fn has_rich_text<'a>(&self, at: impl Into<At<'a>>) -> Result<bool> {
        let address = at.into().resolve()?;
        let mut row = None;
        let Some(entry) = self.store_for_edit(address, &mut row)?.entry(address) else {
            return Ok(false);
        };
        if entry.inline_rich {
            return Ok(true);
        }
        let Some(index) = entry.shared_string else {
            return Ok(false);
        };
        Ok(self.owner.rich_shared_strings()?.offset(index).is_some())
    }

    /// The inline or shared text runs at `at`, with their stored properties.
    /// Returns `None` for plain cells and for markup a run rewrite cannot
    /// preserve, such as phonetic runs and nested run properties.
    ///
    /// # Errors
    ///
    /// The errors of reading the worksheet's cell store or the
    /// shared-string part.
    pub fn rich_text<'a>(&self, at: impl Into<At<'a>>) -> Result<Option<crate::RichText>> {
        self.runs_at::<false>(at.into().resolve()?)
    }

    /// Read the formatted base text for display or conversion, omitting
    /// extension elements and pronunciations. Use [`Self::rich_text`] to
    /// check whether a run edit would keep the stored markup.
    ///
    /// # Errors
    ///
    /// Returns a read error for an invalid cell or unreadable string part.
    pub fn display_runs<'a>(&self, at: impl Into<At<'a>>) -> Result<Option<crate::RichText>> {
        self.runs_at::<true>(at.into().resolve()?)
    }

    fn runs_at<const DISPLAY: bool>(&self, address: Address) -> Result<Option<crate::RichText>> {
        let store = self.store()?;
        let Some(entry) = store.entry(address) else {
            return Ok(None);
        };
        if entry.inline_rich {
            let xml = self.owner.package.get_part(&self.data.part_uri)?.blob();
            let index = self
                .data
                .inline_runs
                .get_or_try_init(|| inline_positions(xml, store))?;
            if !DISPLAY && index.selected.is_some() {
                return inline_rich(xml, &address.a1());
            }
            // A tolerated duplicate coordinate has the last stored value.
            let end = index.positions.partition_point(|p| p.address <= address);
            return match index.positions[..end].last() {
                Some(p) if p.address == address && (DISPLAY || p.canonical) => rich_at::<DISPLAY>(
                    index.selected.as_deref().unwrap_or(xml),
                    p.offset,
                    &index.scopes,
                ),
                _ => Ok(None),
            };
        }
        let Some(index) = entry.shared_string else {
            return Ok(None);
        };
        let items = self.owner.rich_shared_strings()?;
        if items.offset(index).is_none() {
            return Ok(None);
        }
        let Some(uri) = self.owner.shared_strings_uri.as_ref() else {
            return Ok(None);
        };
        items.runs::<DISPLAY>(self.owner.package.get_part(uri)?.blob(), index)
    }

    /// Read requested runs in one inline pass and decode each requested
    /// shared string at most once, even if several cells refer to it.
    pub(crate) fn rich_text_many(
        &self,
        addresses: &[Address],
    ) -> Result<HashMap<Address, Option<crate::RichText>>> {
        let mut values = HashMap::new();
        values
            .try_reserve(addresses.len())
            .map_err(|source| Error::Allocation {
                resource: "rich text values",
                source,
            })?;
        if addresses.is_empty() {
            return Ok(values);
        }

        let store = self.store()?;
        let mut inline = HashMap::new();
        inline
            .try_reserve(addresses.len())
            .map_err(|source| Error::Allocation {
                resource: "inline rich-text addresses",
                source,
            })?;
        let mut shared = HashSet::new();
        shared
            .try_reserve(addresses.len())
            .map_err(|source| Error::Allocation {
                resource: "rich shared-string indexes",
                source,
            })?;
        let mut shared_addresses = Vec::new();
        shared_addresses
            .try_reserve(addresses.len())
            .map_err(|source| Error::Allocation {
                resource: "rich shared-string addresses",
                source,
            })?;
        for &address in addresses {
            values.entry(address).or_insert(None);
            let Some(entry) = store.entry(address) else {
                continue;
            };
            if entry.inline_rich {
                // The scalar reader compares the raw `r` attribute with the
                // canonical address string. Keep that exact source policy in
                // the bulk reader instead of normalizing `$A$1` or lowercase
                // references through `Address::from_a1`.
                inline
                    .entry(address.a1().into_bytes().into_boxed_slice())
                    .or_insert(address);
            } else if let Some(index) = entry.shared_string {
                shared.insert(index);
                shared_addresses.push((address, index));
            }
        }

        if !inline.is_empty() {
            let part = self.owner.package.get_part(&self.data.part_uri)?;
            values.extend(inline_rich_many(part.blob(), &inline)?);
        }

        if !shared.is_empty() {
            // A transfer of plain items does not need the shared part again.
            let rich_indexes = self.owner.rich_shared_strings()?;
            shared.retain(|index| rich_indexes.offset(*index).is_some());
            if shared.is_empty() {
                return Ok(values);
            }
            let Some(uri) = self.owner.shared_strings_uri.as_ref() else {
                return Ok(values);
            };
            let part = self.owner.package.get_part(uri)?;
            let items = rich_indexes.read_many(part.blob(), &shared)?;
            for (address, index) in shared_addresses {
                if let Some(value) = items.get(&index) {
                    values.insert(address, value.clone());
                }
            }
        }

        Ok(values)
    }

    /// Lazily traverse stored cells selected by A1 range, raw zero-based
    /// half-open bounds, or a reusable checked rectangle.
    pub fn cells<'a>(&self, area: impl Into<Area<'a>>) -> Result<Cells<'_>> {
        let range = area.into().resolve()?;
        Ok(self.store()?.cells(range))
    }

    /// The stored record at a position [`Cells::indexed`] reported for this
    /// worksheet, with its coordinate, in O(1); `None` past the last record.
    ///
    /// # Errors
    ///
    /// The errors of reading the worksheet's cell store.
    pub fn record(
        &self,
        index: crate::RecordIndex,
    ) -> Result<Option<(litchi_sheet::Cell, &crate::Cell)>> {
        Ok(self.store()?.record(index))
    }

    /// Lazily traverse validated, non-overlapping merged ranges.
    pub fn merges(&self) -> Result<crate::merge::Merges<'_>> {
        Ok(self.store()?.merges())
    }

    /// Borrow one checked logical row, including an implicit default row.
    pub fn row(&self, at: impl Into<RowAt>) -> Result<Row<'_>> {
        let index = at.into().resolve()?;
        Ok(self.store()?.row(index))
    }

    /// Lazily traverse only explicit worksheet row records.
    pub fn rows(&self) -> Result<Rows<'_>> {
        Ok(self.store()?.rows())
    }

    /// Exact shared-style state contributed by a stored row record.
    ///
    /// `None` means the logical row is implicit. [`LocalStyle::Default`]
    /// means an explicit record applies without a shared-style reference.
    pub fn row_style(&self, at: impl Into<RowAt>) -> Result<Option<LocalStyle>> {
        let index = at.into().resolve()?;
        let Some(entry) = self.store()?.row_entry(index) else {
            return Ok(None);
        };
        entry
            .properties
            .style
            .map_or(Ok(Some(LocalStyle::Default)), |key| {
                self.owner.require_style(key)?;
                Ok(Some(LocalStyle::Shared(Style::from_raw(
                    Arc::clone(&self.owner),
                    key,
                ))))
            })
    }

    /// Borrow one checked logical column, including an implicit default
    /// column. A1 labels such as `"B"` are the primary entry; raw inputs are
    /// zero-based and validated before lookup.
    pub fn column<'a>(&self, at: impl Into<ColumnAt<'a>>) -> Result<Column<'_>> {
        let index = at.into().resolve()?;
        Ok(self.store()?.column(index))
    }

    /// Lazily traverse logical columns covered by explicit property records.
    /// Overlapping producer records have already been resolved using Excel's
    /// last-record-wins semantics.
    pub fn columns(&self) -> Result<Columns<'_>> {
        Ok(self.store()?.columns())
    }

    /// Stored worksheet-grid defaults, if the producer supplied them.
    ///
    /// Absence is preserved rather than guessing a font-dependent row height
    /// or column width.
    pub fn defaults(&self) -> Result<Option<&crate::layout::Defaults>> {
        Ok(self.store()?.defaults())
    }

    /// Exact shared-style state contributed by a column-property record.
    ///
    /// `None` means the logical column is implicit. [`LocalStyle::Default`]
    /// means an explicit record applies without a shared-style reference.
    pub fn column_style<'a>(&self, at: impl Into<ColumnAt<'a>>) -> Result<Option<LocalStyle>> {
        let index = at.into().resolve()?;
        let Some(entry) = self.store()?.column_entry(index) else {
            return Ok(None);
        };
        entry
            .properties
            .style
            .map_or(Ok(Some(LocalStyle::Default)), |key| {
                self.owner.require_style(key)?;
                Ok(Some(LocalStyle::Shared(Style::from_raw(
                    Arc::clone(&self.owner),
                    key,
                ))))
            })
    }

    /// Distinct declared, stored, content, and directly styled cell bounds.
    pub fn extents(&self) -> Result<&Extents> {
        Ok(self.store()?.extents())
    }

    /// Bounding rectangle of stored cell records, distinct from declared,
    /// formatted, and content extents.
    pub fn stored_extent(&self) -> Result<Option<Rect>> {
        Ok(self.store()?.extents().stored())
    }

    /// The repairs made while parsing this worksheet's cells.
    ///
    /// This parses the worksheet if it has not been read yet. Locations are
    /// relative to this worksheet, so [`crate::ToleratedDefect::sheet`] is
    /// `None`. A chart, dialog, or other non-cell sheet reports clean.
    pub fn tolerance_report(&self) -> Result<&ToleranceReport> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Ok(&crate::leniency::CLEAN);
        }
        Ok(self.store()?.tolerance_report())
    }

    /// Whether a direct cell lookup can reuse this promoted worksheet's
    /// validated scalar rows. The unified setter uses this proof only after
    /// promotion from the same source. Other worksheet markup keeps the
    /// source reader's dependency checks, repair reporting and error order.
    #[doc(hidden)]
    pub fn has_independent_scalar_rows(&self) -> Result<bool> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Ok(false);
        }
        let part = self.owner.package.get_part(&self.data.part_uri)?;
        if part.blob().len() < 16 * 1024 {
            return Ok(false);
        }
        Ok(self.data.scalar_index(part.blob(), &self.owner).is_some())
    }

    /// Read one owned coordinate without requiring an index-backed worksheet
    /// to retain the grid for the lifetime of a borrowed cell.
    pub fn owned_cell<'a>(&self, at: impl Into<At<'a>>) -> Result<crate::SourceCellView> {
        let address = at.into().resolve()?;
        let mut row = None;
        Ok(
            match self.store_for_edit(address, &mut row)?.view(address) {
                crate::cell::View::Missing => crate::SourceCellView::Missing,
                crate::cell::View::Covered(r) => crate::SourceCellView::Covered(r),
                crate::cell::View::Stored(cell) => crate::SourceCellView::Stored(cell.clone()),
            },
        )
    }

    pub(super) fn store_for_edit<'a>(
        &'a self,
        address: litchi_sheet::Cell,
        row: &'a mut Option<Store>,
    ) -> Result<&'a Store> {
        if let Some(store) = self.data.cells.get() {
            return Ok(store);
        }
        let part = self.owner.package.get_part(&self.data.part_uri)?;
        if part.blob().len() >= 16 * 1024
            && let Some(index) = self.data.scalar_index(part.blob(), &self.owner)
        {
            if let Some(store) = index.row_store(
                part.blob(),
                address.row(),
                MAX_VALIDATED_STORE_HANDOFF_BYTES,
                || self.owner.shared_strings(),
            ) {
                return Ok(store);
            }
            if let Some(store) = index.read_row(
                part.blob(),
                address.row(),
                MAX_VALIDATED_STORE_HANDOFF_BYTES,
                || self.owner.shared_strings(),
            ) {
                return Ok(row.insert(store));
            }
        }
        self.store()
    }

    pub(super) fn store_for_cell(&self, address: litchi_sheet::Cell) -> Result<&Store> {
        if let Some(store) = self.data.cells.get() {
            return Ok(store);
        }
        if let Some(Some(index)) = self.data.scalar_rows.get() {
            let part = self.owner.package.get_part(&self.data.part_uri)?;
            if let Some(store) = index.row_store(
                part.blob(),
                address.row(),
                MAX_VALIDATED_STORE_HANDOFF_BYTES,
                || self.owner.shared_strings(),
            ) {
                return Ok(store);
            }
        }
        self.store()
    }

    pub(super) fn store(&self) -> Result<&Store> {
        if self.data.kind != WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: self.data.name.clone(),
            });
        }
        if let Some(store) = self.data.cells.get() {
            return Ok(store);
        }

        let part = self.owner.package.get_part(&self.data.part_uri)?;
        let mut parsed = raw::worksheet::parse(part.blob(), || self.owner.shared_strings())?;
        self.owner.repair_styles(&mut parsed)?;
        let _publish_result = self.data.cells.set(parsed);
        self.data
            .cells
            .get()
            .ok_or_else(|| invalid("worksheet cache initialization did not publish a value"))
    }
}

impl Inner {
    pub(super) fn shared_strings(&self) -> Result<Option<&[Text]>> {
        let Some(uri) = self.shared_strings_uri.as_ref() else {
            return Ok(None);
        };
        if let Some(strings) = self.shared_strings.get() {
            return Ok(Some(strings));
        }

        let part = self.package.get_part(uri)?;
        let mut tolerance = ToleranceReport::default();
        let parsed = raw::strings::parse_repairing(part.blob(), &mut tolerance)?;
        // The report is published first, so a published table always has
        // its report; a racing parse of the same bytes reports the same.
        let _publish_result = self.shared_strings_tolerance.set(tolerance);
        let _publish_result = self.shared_strings.set(Arc::new(parsed.into_vec()));
        self.shared_strings
            .get()
            .map(|strings| Some(strings.as_slice()))
            .ok_or_else(|| invalid("shared-string cache initialization did not publish a value"))
    }

    /// The ascending indexes of the shared-string items with rich runs.
    fn rich_shared_strings(&self) -> Result<&RichItems> {
        if let Some(indexes) = self.rich_shared_strings.get() {
            return Ok(indexes);
        }
        let indexes = match self.shared_strings_uri.as_ref() {
            Some(uri) => {
                let xml = self.package.get_part(uri)?.blob();
                // The cell grid has already validated this table. Plain
                // tables need no further parse to enumerate formatted items.
                if self.shared_strings.get().is_some()
                    && memchr::memmem::find(xml, b"<r").is_none()
                    && memchr::memmem::find(xml, b":r").is_none()
                {
                    RichItems::default()
                } else {
                    rich_items(xml)?
                }
            },
            None => RichItems::default(),
        };
        let _publish_result = self.rich_shared_strings.set(indexes);
        self.rich_shared_strings.get().ok_or_else(|| {
            invalid("rich shared-string cache initialization did not publish a value")
        })
    }

    fn style_catalog(&self) -> Result<Option<&raw::styles::Catalog>> {
        let Some(uri) = self.styles_uri.as_ref() else {
            return Ok(None);
        };
        if let Some(styles) = self.styles.get() {
            return Ok(Some(styles));
        }

        let part = self.package.get_part(uri)?;
        let parsed = raw::styles::parse(part.blob())?;
        let _publish_result = self.styles.set(parsed);
        self.styles
            .get()
            .map(Some)
            .ok_or_else(|| invalid("style cache initialization did not publish a value"))
    }

    pub(crate) fn style_count(&self) -> Result<u32> {
        Ok(self.style_catalog()?.map_or(0, raw::styles::Catalog::len))
    }

    /// Readable formatting of shared cell format `key`, read through the
    /// lineage's format-table cache.
    pub(crate) fn format(&self, key: u32) -> Result<Format> {
        Format::new(self.format_table()?, key)
    }

    pub(super) fn format_table(&self) -> Result<Arc<FormatTable>> {
        let uri = self
            .styles_uri
            .as_ref()
            .ok_or_else(|| invalid("workbook has no styles part"))?;
        let payload = self.package.get_part(uri)?.blob_arc();
        let limits = self.package.read_limits();
        let table = self
            .format_cache
            .get_or_build(FormatKey::allocation(&payload), || {
                FormatTable::parse_with_limits(&payload, limits)
            })?;
        Ok(table)
    }

    fn require_style(&self, key: u32) -> Result<()> {
        let len = self.style_count()?;
        if key >= len {
            return Err(invalid(format!(
                "worksheet cell references shared style {key}, but the workbook contains {len} cell formats"
            )));
        }
        Ok(())
    }

    /// Repair stale style indexes in a freshly parsed worksheet store before
    /// it is published to the read cache.
    ///
    /// Each repair is recorded in the store's own tolerance report. The
    /// commit-time verification paths keep using `validate_styles`, which
    /// still refuses a stale index: an edit must not make the repair durable.
    pub(super) fn repair_styles(&self, store: &mut Store) -> Result<()> {
        if !store.references_styles() {
            return Ok(());
        }
        store.repair_style_indexes(self.style_count()?)
    }

    pub(super) fn validate_styles(&self, store: &Store) -> Result<()> {
        if !store.entries().iter().any(|entry| entry.style.is_some())
            && !store
                .row_entries()
                .iter()
                .any(|entry| entry.properties.style.is_some())
            && !store
                .column_entries()
                .iter()
                .any(|entry| entry.properties.style.is_some())
        {
            return Ok(());
        }
        let len = self.style_count()?;
        if let Some(entry) = store
            .entries()
            .iter()
            .find(|entry| entry.style.is_some_and(|key| key >= len))
        {
            return Err(invalid(format!(
                "worksheet cell {} references shared style {}, but the workbook contains {len} cell formats",
                entry.address,
                entry.style.unwrap_or_default()
            )));
        }
        if let Some(entry) = store
            .row_entries()
            .iter()
            .find(|entry| entry.properties.style.is_some_and(|key| key >= len))
        {
            return Err(invalid(format!(
                "worksheet row {} references shared style {}, but the workbook contains {len} cell formats",
                entry.index,
                entry.properties.style.unwrap_or_default()
            )));
        }
        if let Some(entry) = store
            .column_entries()
            .iter()
            .find(|entry| entry.properties.style.is_some_and(|key| key >= len))
        {
            return Err(invalid(format!(
                "worksheet column {} references shared style {}, but the workbook contains {len} cell formats",
                entry.first,
                entry.properties.style.unwrap_or_default()
            )));
        }
        Ok(())
    }

    pub(crate) fn style_fan_out(self: &Arc<Self>, key: u32) -> Result<usize> {
        self.require_style(key)?;
        let mut count = 0usize;
        for data in &self.sheets {
            if data.kind != WorksheetKind::Worksheet {
                continue;
            }
            let sheet = Worksheet {
                owner: Arc::clone(self),
                data: Arc::clone(data),
                policy: None,
            };
            count = count
                .checked_add(
                    sheet
                        .store()?
                        .entries()
                        .iter()
                        .filter(|entry| entry.style.unwrap_or(0) == key)
                        .count(),
                )
                .ok_or_else(|| invalid("shared style fan-out count overflowed usize"))?;
        }
        Ok(count)
    }
}

/// The prefixes in scope when a formatted item is read out of its part.
/// Most parts use only the default namespace. Keep changes to that set,
/// ignoring the many other namespaces declared on a worksheet.
#[derive(Debug, Default)]
struct RunScopes(Vec<(usize, Vec<Box<[u8]>>)>);

impl RunScopes {
    fn capture(&mut self, start: usize, resolver: &quick_xml::name::NamespaceResolver) {
        use quick_xml::name::PrefixDeclaration;
        let active = || {
            resolver.bindings().filter_map(|(prefix, ns)| {
                matches!(
                    ns.as_ref(),
                    raw::namespace::SPREADSHEETML_NAMESPACE
                        | raw::namespace::STRICT_SPREADSHEETML_NAMESPACE
                )
                .then_some(match prefix {
                    PrefixDeclaration::Default => b"".as_slice(),
                    PrefixDeclaration::Named(prefix) => prefix,
                })
            })
        };
        let unchanged = match self.0.last() {
            None => active().eq([b"".as_slice()]),
            Some((_, previous)) => active().eq(previous.iter().map(AsRef::as_ref)),
        };
        if !unchanged {
            self.0.push((start, active().map(Box::from).collect()));
        }
    }

    fn apply(&self, offset: usize, reader: &mut quick_xml::NsReader<&[u8]>) -> Result<()> {
        use quick_xml::name::{Namespace, PrefixDeclaration};
        let mut bind = |prefix: PrefixDeclaration<'_>| {
            reader
                .resolver_mut()
                .add(prefix, Namespace(raw::namespace::SPREADSHEETML_NAMESPACE))
                .map_err(|e| invalid(format!("invalid rich-text prefix: {e}")))
        };
        let end = self.0.partition_point(|p| p.0 <= offset);
        if let Some((_, names)) = self.0[..end].last() {
            for prefix in names {
                bind(if prefix.is_empty() {
                    PrefixDeclaration::Default
                } else {
                    PrefixDeclaration::Named(prefix)
                })?;
            }
        } else {
            bind(PrefixDeclaration::Default)?;
        }
        Ok(())
    }
}

#[derive(Debug)]
struct InlinePosition {
    address: Address,
    offset: usize,
    /// Edits need the exact canonical spelling. A display read can also
    /// use a decoded or lower-case reference accepted by the cell grid.
    canonical: bool,
}

#[derive(Debug)]
struct InlinePositions {
    positions: Box<[InlinePosition]>,
    scopes: RunScopes,
    selected: Option<Box<[u8]>>,
}

/// These two markup compatibility constructs can insert or replace
/// SpreadsheetML children. Ignorable extensions alone cannot do that.
fn may_select_runs(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"AlternateContent").is_some()
        || memchr::memmem::find(xml, b"ProcessContent").is_some()
}

fn selected_runs(xml: &[u8]) -> Result<Option<Box<[u8]>>> {
    if may_select_runs(xml)
        && let std::borrow::Cow::Owned(selected) = litchi_ooxml_common::mce::process_ooxml(xml)?
    {
        return Ok(Some(selected.into_boxed_slice()));
    }
    Ok(None)
}

#[derive(Debug)]
struct SelectedStrings {
    xml: Box<[u8]>,
    original: OnceCell<RichItems>,
}

/// Sorted source positions of shared items that contain formatted runs.
/// Positions refer to the exact shared-string part in this snapshot.
#[derive(Debug, Default)]
pub(super) struct RichItems {
    positions: Box<[(usize, usize)]>,
    scopes: RunScopes,
    selected: Option<Box<SelectedStrings>>,
}

impl RichItems {
    pub(super) fn read(&self, xml: &[u8], index: usize) -> Result<Option<crate::RichText>> {
        self.runs::<false>(xml, index)
    }

    fn runs<const DISPLAY: bool>(
        &self,
        original: &[u8],
        index: usize,
    ) -> Result<Option<crate::RichText>> {
        let Some(offset) = self.offset(index) else {
            return Ok(None);
        };
        let Some(selected) = &self.selected else {
            return rich_at::<DISPLAY>(original, offset, &self.scopes);
        };
        let value = rich_at::<DISPLAY>(&selected.xml, offset, &self.scopes)?;
        if !DISPLAY && value.is_some() {
            // Replacing runs may not discard a compatibility branch or
            // edit a different item when selection shifts the ordinals.
            let raw = selected
                .original
                .get_or_try_init(|| index_shared_runs(original))?;
            let Some(start) = raw.offset(index) else {
                return Ok(None);
            };
            if rich_at::<false>(original, start, &raw.scopes)? != value {
                return Ok(None);
            }
        }
        Ok(value)
    }

    pub(super) fn offset(&self, index: usize) -> Option<usize> {
        self.positions
            .binary_search_by_key(&index, |p| p.0)
            .ok()
            .map(|i| self.positions[i].1)
    }

    fn read_many(
        &self,
        xml: &[u8],
        wanted: &HashSet<usize>,
    ) -> Result<HashMap<usize, Option<crate::RichText>>> {
        let mut values = HashMap::new();
        values
            .try_reserve(wanted.len())
            .map_err(|source| Error::Allocation {
                resource: "rich shared-string values",
                source,
            })?;
        for &index in wanted {
            if self.offset(index).is_some() {
                values.insert(index, self.read(xml, index)?);
            }
        }
        Ok(values)
    }
}

pub(super) fn rich_items(xml: &[u8]) -> Result<RichItems> {
    let Some(selected) = selected_runs(xml)? else {
        return index_shared_runs(xml);
    };
    let mut index = index_shared_runs(&selected)?;
    if !index.positions.is_empty() {
        index.selected = Some(Box::new(SelectedStrings {
            xml: selected,
            original: OnceCell::new(),
        }));
    }
    Ok(index)
}

fn index_shared_runs(xml: &[u8]) -> Result<RichItems> {
    use quick_xml::events::Event;

    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let mut depth = 0usize;
    let mut item = None;
    let mut count = 0usize;
    let mut rich = Vec::new();
    let mut scopes = RunScopes::default();
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("shared-string position overflow"))?;
        let event = reader
            .read_event()
            .map_err(|error| invalid(format!("malformed shared-string part: {error}")))?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                if depth == 0 {
                    scopes.capture(start, reader.resolver());
                } else if depth == 1 && element.local_name().as_ref() == b"si" {
                    let (namespace, _) = reader.resolver().resolve_element(element.name());
                    if raw::namespace::is_spreadsheetml_name(&namespace, element.name(), b"si") {
                        if !empty {
                            item = Some((count, start));
                        }
                        count += 1;
                    }
                } else if depth == 2 && element.local_name().as_ref() == b"r" && item.is_some() {
                    let (namespace, _) = reader.resolver().resolve_element(element.name());
                    if raw::namespace::is_spreadsheetml_name(&namespace, element.name(), b"r")
                        && let Some(position) = item.take()
                    {
                        rich.try_reserve(1).map_err(|source| Error::Allocation {
                            resource: "rich shared-string indexes",
                            source,
                        })?;
                        rich.push(position);
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == 2 {
                    item = None;
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(RichItems {
        positions: rich.into_boxed_slice(),
        scopes,
        selected: None,
    })
}

fn rich_at<const DISPLAY: bool>(
    xml: &[u8],
    offset: usize,
    scopes: &RunScopes,
) -> Result<Option<crate::RichText>> {
    let item = xml
        .get(offset..)
        .ok_or_else(|| invalid("rich text position outside its part"))?;
    let mut reader = quick_xml::NsReader::from_reader(item);
    scopes.apply(offset, &mut reader)?;
    if !matches!(reader.read_event(), Ok(quick_xml::events::Event::Start(_))) {
        return Err(invalid("missing rich-text item at its indexed position"));
    }
    read_runs_inner::<DISPLAY>(&mut reader, false).map(RunsRead::into_value)
}

/// The runs of the inline string of cell `a1` in worksheet `xml`.
pub(crate) fn inline_rich(xml: &[u8], a1: &str) -> Result<Option<crate::RichText>> {
    let mut value = None;
    scan_inline_rich(
        xml,
        |_, key| (key == a1.as_bytes()).then_some(()),
        |(), _, reader| {
            value = read_runs(reader, false)?.into_value();
            Ok(InlineAction::Stop)
        },
    )?;
    Ok(value)
}

/// One pass over requested inline cells, leaving unrelated strings unparsed.
pub(crate) fn inline_rich_many(
    xml: &[u8],
    wanted: &HashMap<Box<[u8]>, Address>,
) -> Result<HashMap<Address, Option<crate::RichText>>> {
    let mut values = HashMap::new();
    values
        .try_reserve(wanted.len())
        .map_err(|source| Error::Allocation {
            resource: "inline rich-text values",
            source,
        })?;
    for &address in wanted.values() {
        values.insert(address, None);
    }
    if !wanted.is_empty() {
        scan_inline_rich(
            xml,
            |_, key| wanted.get(key).copied(),
            |at, _, reader| match read_runs(reader, true)? {
                RunsRead::Complete(rich) => {
                    values.insert(at, rich);
                    Ok(InlineAction::Consumed)
                },
                RunsRead::Aborted => Ok(InlineAction::Stop),
            },
        )?;
    }
    Ok(values)
}

fn inline_positions(xml: &[u8], store: &Store) -> Result<InlinePositions> {
    let mut positions = Vec::new();
    let mut scopes = RunScopes::default();
    let selected = selected_runs(xml)?;
    scan_inline_rich(
        selected.as_deref().unwrap_or(xml),
        |at, key| {
            store
                .entry(at)?
                .inline_rich
                .then(|| (at, key == at.a1().as_bytes()))
        },
        |(address, canonical), offset, reader| {
            scopes.capture(offset, reader.resolver());
            positions
                .try_reserve(1)
                .map_err(|source| Error::Allocation {
                    resource: "inline rich-text positions",
                    source,
                })?;
            positions.push(InlinePosition {
                address,
                offset,
                canonical,
            });
            Ok(InlineAction::Skip)
        },
    )?;
    positions.sort_unstable_by_key(|p| (p.address, p.offset));
    Ok(InlinePositions {
        positions: positions.into_boxed_slice(),
        scopes,
        selected,
    })
}

/// The grid can omit either coordinate. Count empty rows and cells too,
/// but never skip ahead for markup in unrelated namespaces or extensions.
#[derive(Default)]
pub(super) struct TextPosition {
    row: u32,
    column: u32,
}

impl TextPosition {
    pub(super) fn row(&mut self, reference: Option<&str>) -> Result<()> {
        self.row = match reference {
            Some(value) => raw::worksheet::parse_one_based_row(value)?,
            None => self.row.saturating_add(1),
        };
        self.column = 0;
        Ok(())
    }

    pub(super) fn cell(&mut self, reference: Option<&str>) -> Result<Address> {
        self.column = match reference {
            Some(value) => raw::worksheet::parse_a1(value)?.1,
            None => self.column.saturating_add(1),
        };
        Ok(Address::at(self.row - 1, self.column - 1)?)
    }
}

enum InlineAction {
    Stop,
    Consumed,
    Skip,
}

/// Visit selected inline items with the reader just past the opening tag.
/// The visitor may consume the item, record its offset or finish the scan.
fn scan_inline_rich<K>(
    xml: &[u8],
    lookup: impl Fn(Address, &[u8]) -> Option<K>,
    mut visit: impl FnMut(K, usize, &mut quick_xml::NsReader<&[u8]>) -> Result<InlineAction>,
) -> Result<()> {
    use quick_xml::events::Event;
    use raw::namespace::{is_grid_root, is_spreadsheetml_name};
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let mut position = TextPosition::default();
    let mut cell = None;
    let mut depth = 0usize;
    let mut unqualified_root = false;
    loop {
        let offset = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("inline string position overflow"))?;
        let event = reader
            .read_event()
            .map_err(|error| invalid(format!("malformed worksheet part: {error}")))?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let (ns, local) = reader.resolver().resolve_element(element.name());
                let name = local.as_ref();
                let unqualified = matches!(ns, quick_xml::name::ResolveResult::Unbound);
                let grid = is_spreadsheetml_name(&ns, element.name(), name)
                    || (unqualified_root && unqualified);
                match (depth, name) {
                    (0, b"worksheet") if unqualified => unqualified_root = true,
                    (0, _) if is_grid_root(&ns, element.name()) => {},
                    (1, b"sheetData") if grid => {},
                    (2, b"row") if grid => {
                        let reference = litchi_ooxml_common::xml::unqualified_attribute_value(
                            &element,
                            b"r",
                            reader.decoder(),
                        )?;
                        position.row(reference.as_deref())?;
                    },
                    (3, b"c") if grid => {
                        let reference = element
                            .try_get_attribute("r")
                            .map_err(|e| invalid(format!("invalid cell reference: {e}")))?;
                        let decoded = reference
                            .as_ref()
                            .map(|r| {
                                r.decoded_and_normalized_value(
                                    quick_xml::XmlVersion::Explicit1_0,
                                    reader.decoder(),
                                )
                            })
                            .transpose()
                            .map_err(|e| invalid(format!("invalid cell reference: {e}")))?;
                        let at = position.cell(decoded.as_deref())?;
                        // Keep exact matching for explicit source references.
                        cell = if let Some(raw) = reference {
                            lookup(at, raw.value.as_ref())
                        } else {
                            lookup(at, at.a1().as_bytes())
                        };
                    },
                    _ => {
                        if depth == 4
                            && grid
                            && !empty
                            && name == b"is"
                            && let Some(key) = cell.take()
                        {
                            match visit(key, offset, &mut reader)? {
                                InlineAction::Stop => return Ok(()),
                                InlineAction::Consumed => continue,
                                InlineAction::Skip => {},
                            }
                        }
                        if !empty {
                            reader
                                .read_to_end(element.name())
                                .map_err(|e| invalid(format!("malformed worksheet part: {e}")))?;
                        }
                        continue;
                    },
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

/// Read the runs of the string item whose start tag `reader` just read, up
/// to its end tag.
enum RunsRead {
    Complete(Option<crate::RichText>),
    Aborted,
}

impl RunsRead {
    fn into_value(self) -> Option<crate::RichText> {
        match self {
            Self::Complete(value) => value,
            Self::Aborted => None,
        }
    }
}

/// Which element of a string item the run reader is inside. This is a
/// nesting context, not a child order:
///
/// ```text
/// Item --<r>--> Run
/// Run --<rPr>--> RunProperties --</rPr>--> Run
/// Run --<t>--> Text --</t>--> Run
/// Run --</r>--> Item                       (the run is kept)
/// ```
///
/// A run may hold any number of `rPr` and `t` children in any order. A
/// self-closing `rPr` or `t` in `Run` and any self-closing element in
/// `RunProperties` leave the place unchanged. Every other start or
/// self-closing tag makes the item one whose runs are not kept, and the
/// place is not consulted again for that item.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RunPlace {
    Item,
    Run,
    RunProperties,
    Text,
}

fn read_runs(reader: &mut quick_xml::NsReader<&[u8]>, consume_invalid: bool) -> Result<RunsRead> {
    read_runs_inner::<false>(reader, consume_invalid)
}

/// Read-only projection of the base runs before the first annotation.
/// A run edit must still refuse to discard that annotation.
pub(super) fn annotated_runs(
    item: &[u8],
    resolver: &quick_xml::name::NamespaceResolver,
) -> Result<Option<crate::RichText>> {
    let mut reader = quick_xml::NsReader::from_reader(item);
    reader.resolver_mut().clone_from(resolver);
    reader
        .read_event()
        .map_err(|e| invalid(format!("invalid annotated item: {e}")))?;
    read_runs_inner::<true>(&mut reader, false).map(RunsRead::into_value)
}

fn read_runs_inner<const DISPLAY: bool>(
    reader: &mut quick_xml::NsReader<&[u8]>,
    consume_invalid: bool,
) -> Result<RunsRead> {
    use quick_xml::events::Event;
    let attributes = |element: &quick_xml::events::BytesStart<'_>| -> Result<Box<str>> {
        let raw = std::str::from_utf8(element.attributes_raw())
            .map_err(|error| invalid(format!("string attributes are not UTF-8: {error}")))?;
        Ok(raw.trim().into())
    };
    let local = |element: &quick_xml::events::BytesStart<'_>| -> Result<Box<str>> {
        std::str::from_utf8(element.local_name().as_ref())
            .map(Into::into)
            .map_err(|error| invalid(format!("string element name is not UTF-8: {error}")))
    };
    let mut runs: Vec<crate::RichRun> = Vec::new();
    let mut properties: Option<Vec<(Box<str>, Box<str>)>> = None;
    let mut text = String::new();
    // Depth below the item, and the element the reader is inside.
    let mut depth = 0usize;
    let mut place = RunPlace::Item;
    let mut valid = true;
    // Standalone, unqualified fragments use local names. A workbook
    // item always inherits at least one SpreadsheetML binding.
    let scoped = reader.resolver().bindings().next().is_some();
    loop {
        let event = match reader.read_event() {
            Ok(event) => event,
            Err(_error) if consume_invalid && !valid => return Ok(RunsRead::Aborted),
            Err(error) => return Err(invalid(format!("malformed string item: {error}"))),
        };
        if scoped && let Event::Start(element) | Event::Empty(element) = &event {
            let (namespace, local) = reader.resolver().resolve_element(element.name());
            if !raw::namespace::is_spreadsheetml_name(&namespace, element.name(), local.as_ref()) {
                if DISPLAY {
                    if matches!(event, Event::Start(_)) {
                        reader
                            .read_to_end(element.name())
                            .map_err(|e| invalid(format!("invalid string extension: {e}")))?;
                    }
                    continue;
                }
                // An editable projection must also preserve extension markup.
                valid = false;
            }
        }
        if DISPLAY
            && depth == 0
            && matches!(&event, Event::Start(e) | Event::Empty(e)
            if matches!(e.local_name().as_ref(), b"rPh" | b"phoneticPr"))
        {
            return Ok(RunsRead::Complete(
                (!runs.is_empty()).then(|| crate::RichText::from_runs(runs)),
            ));
        }
        match event {
            Event::Start(element) => {
                depth += 1;
                if !valid {
                    if !consume_invalid {
                        return Ok(RunsRead::Complete(None));
                    }
                    continue;
                }
                match (depth, element.local_name().as_ref(), place) {
                    (1, b"r", RunPlace::Item) => {
                        place = RunPlace::Run;
                        properties = None;
                        text.clear();
                    },
                    (2, b"rPr", RunPlace::Run) => {
                        place = RunPlace::RunProperties;
                        properties = Some(Vec::new());
                    },
                    (2, b"t", RunPlace::Run) => place = RunPlace::Text,
                    // Markup-compatibility processing can expand an empty
                    // font property into separate start and end tags.
                    (3, _, RunPlace::RunProperties) if reader.get_ref().starts_with(b"</") => {
                        if !matches!(reader.read_event(), Ok(Event::End(end)) if end.name() == element.name())
                        {
                            return Ok(RunsRead::Complete(None));
                        }
                        if let Some(properties) = properties.as_mut() {
                            properties.push((local(&element)?, attributes(&element)?));
                        }
                        depth -= 1;
                    },
                    // A plain `t` beside runs, `rPh`, `phoneticPr` or
                    // children with content are not kept by a run rewrite.
                    _ if consume_invalid => valid = false,
                    _ => return Ok(RunsRead::Complete(None)),
                }
            },
            Event::Empty(element) => {
                if !valid {
                    if !consume_invalid {
                        return Ok(RunsRead::Complete(None));
                    }
                    continue;
                }
                match (depth, place) {
                    (2, RunPlace::RunProperties) => {
                        if let Some(properties) = properties.as_mut() {
                            properties.push((local(&element)?, attributes(&element)?));
                        }
                    },
                    (1, RunPlace::Run) if element.local_name().as_ref() == b"rPr" => {
                        properties = Some(Vec::new());
                    },
                    (1, RunPlace::Run) if element.local_name().as_ref() == b"t" => {},
                    _ if consume_invalid => valid = false,
                    _ => return Ok(RunsRead::Complete(None)),
                }
            },
            Event::Text(value) if valid && place == RunPlace::Text => text.push_str(
                &value
                    .xml10_content()
                    .map_err(|error| invalid(format!("string text: {error}")))?,
            ),
            Event::CData(value) if valid && place == RunPlace::Text => text.push_str(
                &value
                    .xml10_content()
                    .map_err(|error| invalid(format!("string text: {error}")))?,
            ),
            Event::GeneralRef(reference) if valid && place == RunPlace::Text => {
                text.push_str(&litchi_ooxml_common::xml::decode_xml_reference(&reference)?);
            },
            Event::End(_) => {
                if depth == 0 {
                    return Ok(RunsRead::Complete(
                        (valid && !runs.is_empty()).then(|| crate::RichText::from_runs(runs)),
                    ));
                }
                if !valid {
                    if !consume_invalid {
                        return Ok(RunsRead::Complete(None));
                    }
                    depth = depth.saturating_sub(1);
                    continue;
                }
                match (depth, place) {
                    (2, RunPlace::RunProperties | RunPlace::Text) => place = RunPlace::Run,
                    (1, RunPlace::Run) => {
                        let decoded = raw::strings::decode_spreadsheet_text(&text)?;
                        runs.push(crate::RichRun::with_properties(
                            properties.take().map(Vec::into_boxed_slice),
                            decoded,
                        ));
                        place = RunPlace::Item;
                    },
                    _ => {},
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => {
                return Ok(if consume_invalid {
                    RunsRead::Aborted
                } else {
                    RunsRead::Complete(None)
                });
            },
            _ => {},
        }
    }
}

#[cfg(test)]
mod rich_item_tests {
    use std::collections::{HashMap, HashSet};

    use litchi_sheet::Cell as Address;

    #[test]
    fn inline_lookups_count_implicit_and_empty_rows_and_cells() {
        let xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:a="urn:other">
          <sheetData><row r="6"/><row/><a:row r="80"/><row>
            <c r="C8"/><a:c r="K8"/><c xmlns="" r="J8"/><c/>
            <c t="inlineStr"><is><r><rPr><i/></rPr><t>first</t></r></is></c>
            <c r="G8"><v>1</v></c>
            <c t="inlineStr"><is><r><t>last</t></r></is></c>
          </row></sheetData>
          <extLst><ext><c r="E8"><is><r><t>other</t></r></is></c></ext></extLst>
        </worksheet>"#;
        let requested = ["E8", "H8"].map(|key| {
            (
                key.as_bytes().to_vec().into_boxed_slice(),
                Address::from_a1(key).unwrap(),
            )
        });
        let values = super::inline_rich_many(xml, &HashMap::from(requested)).unwrap();
        for (key, text) in [("E8", "first"), ("H8", "last")] {
            let rich = super::inline_rich(xml, key).unwrap().unwrap();
            assert_eq!(rich.text(), text);
            assert_eq!(
                values[&Address::from_a1(key).unwrap()].as_ref(),
                Some(&rich)
            );
        }
        assert!(super::inline_rich(xml, "D8").unwrap().is_none());
    }

    #[test]
    fn bulk_rich_readers_keep_requested_runs_only() {
        let inline = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>outside</t></r></is></c><c r="B1" t="inlineStr"><is><r><rPr><i/></rPr><t>inside</t></r></is></c><c r="C1"><v>3</v></c></row></sheetData></worksheet>"#;
        let requested = HashMap::from([
            (
                b"B1".to_vec().into_boxed_slice(),
                Address::from_a1("B1").expect("B1"),
            ),
            (
                b"C1".to_vec().into_boxed_slice(),
                Address::from_a1("C1").expect("C1"),
            ),
        ]);
        let values = super::inline_rich_many(inline, &requested).expect("inline values");
        assert_eq!(
            values[&Address::from_a1("B1").expect("B1")]
                .as_ref()
                .expect("requested runs")
                .text(),
            "inside"
        );
        assert!(values[&Address::from_a1("C1").expect("C1")].is_none());
        assert!(!values.contains_key(&Address::from_a1("A1").expect("A1")));

        // Bulk lookup keeps the scalar reader's raw-address policy: a
        // lowercase source attribute is not normalized into the requested
        // canonical address.
        let noncanonical = br#"<worksheet><sheetData><row><c r="b1" t="inlineStr"><is><r><t>lowercase</t></r></is></c></row></sheetData></worksheet>"#;
        let requested = HashMap::from([(
            b"B1".to_vec().into_boxed_slice(),
            Address::from_a1("B1").expect("B1"),
        )]);
        let values = super::inline_rich_many(noncanonical, &requested).expect("raw addresses");
        assert!(values[&Address::from_a1("B1").expect("B1")].is_none());

        // An unsupported run shape still yields the scalar reader's `None`
        // without turning a malformed trailing tail into a new parse error.
        let malformed_tail =
            br#"<worksheet><sheetData><row><c r="A1" t="inlineStr"><is><r><rPh/></is></c><broken"#;
        let requested = HashMap::from([(
            b"A1".to_vec().into_boxed_slice(),
            Address::from_a1("A1").expect("A1"),
        )]);
        let values = super::inline_rich_many(malformed_tail, &requested)
            .expect("unsupported rich shape remains non-fatal");
        assert!(values[&Address::from_a1("A1").expect("A1")].is_none());

        let shared = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>outside</t></si><si><r><rPr><b/></rPr><t>inside</t></r></si><si><r><rPr><i/></rPr><t>also outside</t></r></si></sst>"#;
        let requested = HashSet::from([1usize]);
        let values = super::rich_items(shared)
            .unwrap()
            .read_many(shared, &requested)
            .expect("shared values");
        assert_eq!(
            values[&1].as_ref().expect("requested runs").text(),
            "inside"
        );
        assert!(!values.contains_key(&2));
    }

    #[test]
    fn rich_items_lists_the_items_with_runs() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4"><si><t>plain</t></si><si><r><rPr><b/></rPr><t>rich</t></r><r><t> text</t></r></si><si/><si><t>x</t><rPh sb="0" eb="1"><t>y</t></rPh></si><si><r><t>z</t></r></si></sst>"#;
        let items = super::rich_items(xml).unwrap();
        assert_eq!(
            items.positions.iter().map(|x| x.0).collect::<Vec<_>>(),
            [1, 4]
        );
        for (index, text) in [(4, "z"), (1, "rich text"), (1, "rich text")] {
            assert_eq!(items.read(xml, index).unwrap().unwrap().text(), text);
        }
        assert!(super::rich_items(b"<sst").is_err());
    }

    #[test]
    fn shared_run_positions_ignore_extension_items_and_empty_items() {
        let xml = br#"<?xml version="1.0"?>
            <s:sst xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:a="urn:extension">
            <s:si/><a:si><a:r><a:t>extension</a:t></a:r></a:si>
            <s:si><s:t>plain</s:t><a:r/></s:si>
            <!-- stored independently of the string index -->
            <s:si><s:r><s:t>second</s:t></s:r><s:r><s:t> run</s:t></s:r></s:si>
            <s:si><s:r><s:t>last</s:t></s:r></s:si></s:sst>"#;
        let items = super::rich_items(xml).unwrap();
        assert!(items.offset(0).is_none());
        assert!(items.offset(1).is_none());
        let selected = items.read_many(xml, &HashSet::from([3, 0, 2])).unwrap();
        assert_eq!(selected.len(), 2);
        assert_eq!(selected[&2].as_ref().unwrap().text(), "second run");
        assert_eq!(selected[&3].as_ref().unwrap().text(), "last");
    }

    #[test]
    fn rich_item_keeps_each_runs_properties() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>plain</t></si><si><r><rPr><b/><sz val="11"/><color rgb="FFFF0000"/></rPr><t>rich &amp; </t></r><r><t xml:space="preserve">text_x0009_</t></r></si><si><t>x</t><rPh sb="0" eb="1"><t>y</t></rPh></si><si><r><t>a</t></r><rPh sb="0" eb="1"><t>y</t></rPh></si></sst>"#;
        let positions = super::rich_items(xml).unwrap();
        let rich_item = |index| positions.read(xml, index).unwrap();
        assert_eq!(rich_item(0), None);
        let rich = rich_item(1).unwrap();
        assert_eq!(rich.text(), "rich & text\t");
        assert_eq!(rich.runs().len(), 2);
        assert!(rich.runs()[0].is_formatted());
        assert!(!rich.runs()[1].is_formatted());
        let properties = rich.runs()[0].properties.as_deref().unwrap();
        assert_eq!(&*properties[1].0, "sz");
        assert_eq!(&*properties[1].1, r#"val="11""#);
        assert_eq!(rich_item(2), None);
        assert_eq!(rich_item(3), None);
        assert_eq!(rich_item(9), None);
    }

    /// What `read_runs` returns for `document`, whose first tag opens the
    /// string item, and the source text the reader has not consumed.
    fn runs_outcome(document: &str, consume_invalid: bool) -> String {
        let mut reader = quick_xml::NsReader::from_reader(document.as_bytes());
        assert!(matches!(
            reader.read_event(),
            Ok(quick_xml::events::Event::Start(_))
        ));
        let outcome = match super::read_runs(&mut reader, consume_invalid) {
            Ok(super::RunsRead::Complete(Some(value))) => value
                .runs()
                .iter()
                .map(|run| format!("{:?}{:?}", run.properties, run.text()))
                .collect::<Vec<_>>()
                .join(" + "),
            Ok(super::RunsRead::Complete(None)) => "no runs".to_owned(),
            Ok(super::RunsRead::Aborted) => "aborted".to_owned(),
            Err(error) => format!("{error:?}"),
        };
        let consumed = usize::try_from(reader.buffer_position()).expect("reader position");
        format!("{outcome}, left {:?}", &document[consumed..])
    }

    #[test]
    fn run_nesting_matrix_is_stable() {
        let items: &[(&str, &str)] = &[
            ("empty item", ""),
            ("plain t", "<t>plain</t>"),
            ("empty t in item", "<t/>"),
            ("run with t", "<r><t>a</t></r>"),
            (
                "run with rPr and t",
                r#"<r><rPr><b/><sz val="11"/></rPr><t>a</t></r>"#,
            ),
            ("run with empty rPr and t", "<r><rPr/><t>a</t></r>"),
            (
                "run with open empty rPr and t",
                "<r><rPr></rPr><t>a</t></r>",
            ),
            ("run with empty t", "<r><t/></r>"),
            ("run with rPr only", "<r><rPr><b/></rPr></r>"),
            ("run without children", "<r></r>"),
            ("empty run", "<r/>"),
            ("two runs", "<r><t>a</t></r><r><t>b</t></r>"),
            (
                "formatted run, then bare run",
                "<r><rPr><b/></rPr><t>a</t></r><r><t>b</t></r>",
            ),
            ("run, then empty run", "<r><t>a</t></r><r/>"),
            ("rPr outside a run", "<rPr><b/></rPr>"),
            ("empty rPr outside a run", "<rPr/>"),
            (
                "rPr outside a run, then run",
                "<rPr><b/></rPr><r><t>a</t></r>",
            ),
            (
                "run, then rPr outside a run",
                "<r><t>a</t></r><rPr><b/></rPr>",
            ),
            ("run, then empty rPr outside a run", "<r><t>a</t></r><rPr/>"),
            ("t inside rPr", "<r><rPr><t>x</t></rPr><t>a</t></r>"),
            ("empty t inside rPr", "<r><rPr><t/></rPr><t>a</t></r>"),
            ("empty rPr inside rPr", "<r><rPr><rPr/></rPr><t>a</t></r>"),
            (
                "rPr inside rPr",
                "<r><rPr><rPr><b/></rPr></rPr><t>a</t></r>",
            ),
            ("empty r inside rPr", "<r><rPr><r/></rPr><t>a</t></r>"),
            (
                "property with content",
                "<r><rPr><b>x</b></rPr><t>a</t></r>",
            ),
            ("rPr inside t", "<r><t><rPr><b/></rPr></t></r>"),
            ("empty rPr inside t", "<r><t>a<rPr/>b</t></r>"),
            ("t inside t", "<r><t>a<t>b</t>c</t></r>"),
            ("empty t inside t", "<r><t>a<t/>b</t></r>"),
            ("run inside t", "<r><t>a<r><t>b</t></r></t></r>"),
            ("nested run", "<r><r><t>a</t></r></r>"),
            ("nested empty run", "<r><r/><t>a</t></r>"),
            ("run inside rPr", "<r><rPr><r><t>a</t></r></rPr></r>"),
            ("rPr after t", "<r><t>a</t><rPr><b/></rPr></r>"),
            ("empty rPr after t", "<r><rPr><b/></rPr><t>a</t><rPr/></r>"),
            ("two t", "<r><t>a</t><t>b</t></r>"),
            ("t, then empty t", "<r><t>a</t><t/></r>"),
            ("two rPr", "<r><rPr><b/></rPr><rPr><i/></rPr><t>a</t></r>"),
            (
                "rPr, then empty rPr",
                "<r><rPr><b/></rPr><rPr/><t>a</t></r>",
            ),
            (
                "text at each level",
                "0<r>1<rPr>2<b/>3</rPr>4<t>5</t>6</r>7",
            ),
            (
                "reference and CDATA in t",
                "<r><t>a&amp;<![CDATA[<b>]]>&#65;_x0042_</t></r>",
            ),
            (
                "reference and CDATA outside t",
                "&amp;<r>&amp;<![CDATA[x]]><rPr>&amp;<b/></rPr><t>a</t></r>",
            ),
            ("unknown reference in t", "<r><t>&bogus;</t></r>"),
            ("comment in t", "<r><t>a<!--x-->b</t></r>"),
            ("unknown element in run", "<r><t>a</t><x></x></r>"),
            ("unknown empty element in run", "<r><t>a</t><x/></r>"),
            ("unknown element in item", "<x><r><t>a</t></r></x>"),
            ("plain t beside a run", "<r><t>a</t></r><t>b</t>"),
            ("plain t before a run", "<t>b</t><r><t>a</t></r>"),
            (
                "phonetic run beside a run",
                r#"<r><t>a</t></r><rPh sb="0" eb="1"><t>y</t></rPh>"#,
            ),
            (
                "phonetic properties beside a run",
                r#"<r><t>a</t></r><phoneticPr fontId="1"/>"#,
            ),
            (
                "prefixed names",
                r#"<x:r xmlns:x="urn:x"><x:rPr><x:b/></x:rPr><x:t>a</x:t></x:r>"#,
            ),
            ("mismatched end inside a run", "<r><t>a</t></x>"),
            ("mismatched end after an invalid child", "<r><x/></y></r>"),
        ];
        let mut actual: Vec<(String, String)> = Vec::new();
        for (label, body) in items {
            let document = format!("<si>{body}</si><tail/>");
            for (mode, consume_invalid) in [("stop", false), ("drain", true)] {
                actual.push((
                    format!("{label} ({mode})"),
                    runs_outcome(&document, consume_invalid),
                ));
            }
        }
        // Items the source does not finish.
        for (label, document) in [
            ("end of input in item", "<si>"),
            ("end of input in run", "<si><r>"),
            ("end of input in t", "<si><r><t>a"),
            ("end of input after run", "<si><r><t>a</t></r>"),
            ("end of input after invalid child", "<si><x/>"),
            ("broken tag in run", "<si><r><t>a</t><broken"),
            ("broken tag after invalid child", "<si><r><rPh/></r><broken"),
            ("broken tag after item", "<si><r><t>a</t></r></si><broken"),
        ] {
            for (mode, consume_invalid) in [("stop", false), ("drain", true)] {
                actual.push((
                    format!("{label} ({mode})"),
                    runs_outcome(document, consume_invalid),
                ));
            }
        }
        let expected: &[(&str, &str)] = &[
            ("empty item (stop)", "no runs, left \"<tail/>\""),
            ("empty item (drain)", "no runs, left \"<tail/>\""),
            ("plain t (stop)", "no runs, left \"plain</t></si><tail/>\""),
            ("plain t (drain)", "no runs, left \"<tail/>\""),
            ("empty t in item (stop)", "no runs, left \"</si><tail/>\""),
            ("empty t in item (drain)", "no runs, left \"<tail/>\""),
            ("run with t (stop)", "None\"a\", left \"<tail/>\""),
            ("run with t (drain)", "None\"a\", left \"<tail/>\""),
            (
                "run with rPr and t (stop)",
                "Some([(\"b\", \"\"), (\"sz\", \"val=\\\"11\\\"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "run with rPr and t (drain)",
                "Some([(\"b\", \"\"), (\"sz\", \"val=\\\"11\\\"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "run with empty rPr and t (stop)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "run with empty rPr and t (drain)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "run with open empty rPr and t (stop)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "run with open empty rPr and t (drain)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            ("run with empty t (stop)", "None\"\", left \"<tail/>\""),
            ("run with empty t (drain)", "None\"\", left \"<tail/>\""),
            (
                "run with rPr only (stop)",
                "Some([(\"b\", \"\")])\"\", left \"<tail/>\"",
            ),
            (
                "run with rPr only (drain)",
                "Some([(\"b\", \"\")])\"\", left \"<tail/>\"",
            ),
            ("run without children (stop)", "None\"\", left \"<tail/>\""),
            ("run without children (drain)", "None\"\", left \"<tail/>\""),
            ("empty run (stop)", "no runs, left \"</si><tail/>\""),
            ("empty run (drain)", "no runs, left \"<tail/>\""),
            ("two runs (stop)", "None\"a\" + None\"b\", left \"<tail/>\""),
            (
                "two runs (drain)",
                "None\"a\" + None\"b\", left \"<tail/>\"",
            ),
            (
                "formatted run, then bare run (stop)",
                "Some([(\"b\", \"\")])\"a\" + None\"b\", left \"<tail/>\"",
            ),
            (
                "formatted run, then bare run (drain)",
                "Some([(\"b\", \"\")])\"a\" + None\"b\", left \"<tail/>\"",
            ),
            (
                "run, then empty run (stop)",
                "no runs, left \"</si><tail/>\"",
            ),
            ("run, then empty run (drain)", "no runs, left \"<tail/>\""),
            (
                "rPr outside a run (stop)",
                "no runs, left \"<b/></rPr></si><tail/>\"",
            ),
            ("rPr outside a run (drain)", "no runs, left \"<tail/>\""),
            (
                "empty rPr outside a run (stop)",
                "no runs, left \"</si><tail/>\"",
            ),
            (
                "empty rPr outside a run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "rPr outside a run, then run (stop)",
                "no runs, left \"<b/></rPr><r><t>a</t></r></si><tail/>\"",
            ),
            (
                "rPr outside a run, then run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "run, then rPr outside a run (stop)",
                "no runs, left \"<b/></rPr></si><tail/>\"",
            ),
            (
                "run, then rPr outside a run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "run, then empty rPr outside a run (stop)",
                "no runs, left \"</si><tail/>\"",
            ),
            (
                "run, then empty rPr outside a run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "t inside rPr (stop)",
                "no runs, left \"x</t></rPr><t>a</t></r></si><tail/>\"",
            ),
            ("t inside rPr (drain)", "no runs, left \"<tail/>\""),
            (
                "empty t inside rPr (stop)",
                "Some([(\"t\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "empty t inside rPr (drain)",
                "Some([(\"t\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "empty rPr inside rPr (stop)",
                "Some([(\"rPr\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "empty rPr inside rPr (drain)",
                "Some([(\"rPr\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "rPr inside rPr (stop)",
                "no runs, left \"<b/></rPr></rPr><t>a</t></r></si><tail/>\"",
            ),
            ("rPr inside rPr (drain)", "no runs, left \"<tail/>\""),
            (
                "empty r inside rPr (stop)",
                "Some([(\"r\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "empty r inside rPr (drain)",
                "Some([(\"r\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "property with content (stop)",
                "no runs, left \"x</b></rPr><t>a</t></r></si><tail/>\"",
            ),
            ("property with content (drain)", "no runs, left \"<tail/>\""),
            (
                "rPr inside t (stop)",
                "no runs, left \"<b/></rPr></t></r></si><tail/>\"",
            ),
            ("rPr inside t (drain)", "no runs, left \"<tail/>\""),
            (
                "empty rPr inside t (stop)",
                "no runs, left \"b</t></r></si><tail/>\"",
            ),
            ("empty rPr inside t (drain)", "no runs, left \"<tail/>\""),
            (
                "t inside t (stop)",
                "no runs, left \"b</t>c</t></r></si><tail/>\"",
            ),
            ("t inside t (drain)", "no runs, left \"<tail/>\""),
            (
                "empty t inside t (stop)",
                "no runs, left \"b</t></r></si><tail/>\"",
            ),
            ("empty t inside t (drain)", "no runs, left \"<tail/>\""),
            (
                "run inside t (stop)",
                "no runs, left \"<t>b</t></r></t></r></si><tail/>\"",
            ),
            ("run inside t (drain)", "no runs, left \"<tail/>\""),
            (
                "nested run (stop)",
                "no runs, left \"<t>a</t></r></r></si><tail/>\"",
            ),
            ("nested run (drain)", "no runs, left \"<tail/>\""),
            (
                "nested empty run (stop)",
                "no runs, left \"<t>a</t></r></si><tail/>\"",
            ),
            ("nested empty run (drain)", "no runs, left \"<tail/>\""),
            (
                "run inside rPr (stop)",
                "no runs, left \"<t>a</t></r></rPr></r></si><tail/>\"",
            ),
            ("run inside rPr (drain)", "no runs, left \"<tail/>\""),
            (
                "rPr after t (stop)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "rPr after t (drain)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "empty rPr after t (stop)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "empty rPr after t (drain)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            ("two t (stop)", "None\"ab\", left \"<tail/>\""),
            ("two t (drain)", "None\"ab\", left \"<tail/>\""),
            ("t, then empty t (stop)", "None\"a\", left \"<tail/>\""),
            ("t, then empty t (drain)", "None\"a\", left \"<tail/>\""),
            (
                "two rPr (stop)",
                "Some([(\"i\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "two rPr (drain)",
                "Some([(\"i\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "rPr, then empty rPr (stop)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "rPr, then empty rPr (drain)",
                "Some([])\"a\", left \"<tail/>\"",
            ),
            (
                "text at each level (stop)",
                "Some([(\"b\", \"\")])\"5\", left \"<tail/>\"",
            ),
            (
                "text at each level (drain)",
                "Some([(\"b\", \"\")])\"5\", left \"<tail/>\"",
            ),
            (
                "reference and CDATA in t (stop)",
                "None\"a&<b>AB\", left \"<tail/>\"",
            ),
            (
                "reference and CDATA in t (drain)",
                "None\"a&<b>AB\", left \"<tail/>\"",
            ),
            (
                "reference and CDATA outside t (stop)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "reference and CDATA outside t (drain)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "unknown reference in t (stop)",
                "Xml(Invalid(\"unsupported XML entity reference '&bogus;'\")), left \"</t></r></si><tail/>\"",
            ),
            (
                "unknown reference in t (drain)",
                "Xml(Invalid(\"unsupported XML entity reference '&bogus;'\")), left \"</t></r></si><tail/>\"",
            ),
            ("comment in t (stop)", "None\"ab\", left \"<tail/>\""),
            ("comment in t (drain)", "None\"ab\", left \"<tail/>\""),
            (
                "unknown element in run (stop)",
                "no runs, left \"</x></r></si><tail/>\"",
            ),
            (
                "unknown element in run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "unknown empty element in run (stop)",
                "no runs, left \"</r></si><tail/>\"",
            ),
            (
                "unknown empty element in run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "unknown element in item (stop)",
                "no runs, left \"<r><t>a</t></r></x></si><tail/>\"",
            ),
            (
                "unknown element in item (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "plain t beside a run (stop)",
                "no runs, left \"b</t></si><tail/>\"",
            ),
            ("plain t beside a run (drain)", "no runs, left \"<tail/>\""),
            (
                "plain t before a run (stop)",
                "no runs, left \"b</t><r><t>a</t></r></si><tail/>\"",
            ),
            ("plain t before a run (drain)", "no runs, left \"<tail/>\""),
            (
                "phonetic run beside a run (stop)",
                "no runs, left \"<t>y</t></rPh></si><tail/>\"",
            ),
            (
                "phonetic run beside a run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "phonetic properties beside a run (stop)",
                "no runs, left \"</si><tail/>\"",
            ),
            (
                "phonetic properties beside a run (drain)",
                "no runs, left \"<tail/>\"",
            ),
            (
                "prefixed names (stop)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "prefixed names (drain)",
                "Some([(\"b\", \"\")])\"a\", left \"<tail/>\"",
            ),
            (
                "mismatched end inside a run (stop)",
                "Invalid(\"malformed string item: ill-formed document: expected `</r>`, but `</x>` was found\"), left \"</si><tail/>\"",
            ),
            (
                "mismatched end inside a run (drain)",
                "Invalid(\"malformed string item: ill-formed document: expected `</r>`, but `</x>` was found\"), left \"</si><tail/>\"",
            ),
            (
                "mismatched end after an invalid child (stop)",
                "no runs, left \"</y></r></si><tail/>\"",
            ),
            (
                "mismatched end after an invalid child (drain)",
                "aborted, left \"</r></si><tail/>\"",
            ),
            ("end of input in item (stop)", "no runs, left \"\""),
            ("end of input in item (drain)", "aborted, left \"\""),
            ("end of input in run (stop)", "no runs, left \"\""),
            ("end of input in run (drain)", "aborted, left \"\""),
            ("end of input in t (stop)", "no runs, left \"\""),
            ("end of input in t (drain)", "aborted, left \"\""),
            ("end of input after run (stop)", "no runs, left \"\""),
            ("end of input after run (drain)", "aborted, left \"\""),
            (
                "end of input after invalid child (stop)",
                "no runs, left \"\"",
            ),
            (
                "end of input after invalid child (drain)",
                "aborted, left \"\"",
            ),
            (
                "broken tag in run (stop)",
                "Invalid(\"malformed string item: syntax error: tag not closed: `>` not found before end of input\"), left \"\"",
            ),
            (
                "broken tag in run (drain)",
                "Invalid(\"malformed string item: syntax error: tag not closed: `>` not found before end of input\"), left \"\"",
            ),
            (
                "broken tag after invalid child (stop)",
                "no runs, left \"</r><broken\"",
            ),
            (
                "broken tag after invalid child (drain)",
                "aborted, left \"\"",
            ),
            (
                "broken tag after item (stop)",
                "None\"a\", left \"<broken\"",
            ),
            (
                "broken tag after item (drain)",
                "None\"a\", left \"<broken\"",
            ),
        ];
        let same = actual.len() == expected.len()
            && actual.iter().zip(expected).all(
                |((label, outcome), (expected_label, expected_outcome))| {
                    label == expected_label && outcome == expected_outcome
                },
            );
        let observed: String = actual
            .iter()
            .map(|(label, outcome)| format!("({label:?}, {outcome:?}),\n"))
            .collect();
        assert!(same, "observed rows:\n{observed}");
    }
}

#[cfg(test)]
mod rich_text_write_tests {
    use crate::{Package, RichText};

    /// A workbook whose `A1` shows a formatted shared string.
    fn rich_workbook() -> crate::Result<Package> {
        let mut edit = Package::new()?.edit()?;
        edit.sheet("Sheet1")?
            .expect("worksheet")
            .set_rich_text("A1", RichText::plain("x"))?;
        edit.commit()
            .map(crate::workbook::edit::Commit::into_package)
    }

    #[test]
    fn a_rewritten_rich_string_keeps_each_runs_properties() -> crate::Result<()> {
        // A shared-string item with two runs, through the reader.
        let item = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><b/><sz val="11"/></rPr><t>Hello </t></r><r><rPr><i/></rPr><t>world</t></r></si></sst>"#;
        let mut rich = super::rich_items(item)?.read(item, 0)?.expect("rich item");
        rich.set_run_text(0, "Bye ")?;
        let mut edit = rich_workbook()?.edit()?;
        edit.sheet("Sheet1")?
            .expect("worksheet")
            .set_rich_text("B2", rich)?;
        let package = edit.commit()?.into_package();
        let workbook = package.workbook();
        let sheet = workbook.sheet("Sheet1")?.expect("worksheet");
        assert!(sheet.has_rich_text("B2")?);
        let read = sheet.rich_text("B2")?.expect("inline runs");
        assert_eq!(read.runs().len(), 2);
        assert_eq!(read.text(), "Bye world");
        assert!(read.runs()[1].is_formatted());
        let mut edit = package.edit()?;
        let sheet = edit.sheet("Sheet1")?.expect("worksheet");
        let crate::State::Cell {
            content: crate::Cell::Value(crate::Value::Text(text)),
            ..
        } = sheet.state("B2")?
        else {
            panic!("a text cell");
        };
        assert_eq!(text.as_str(), "Bye world");
        Ok(())
    }

    /// Typed run fonts: reads of stored markup, changes that keep the
    /// properties they do not name, and the source-backed read.
    #[test]
    fn run_fonts_read_and_change_in_place() -> crate::Result<()> {
        use crate::style::{FontChange, FontColor, Script, Underline};
        use crate::{Rgb, RichRun};

        let item = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><b/><i val="0"/><sz val="11"/><color theme="1" tint="-0.25"/><rFont val="Calibri &amp; Co"/><family val="2"/><scheme val="minor"/></rPr><t>A</t></r><r><t>B</t></r></si></sst>"#;
        let mut rich = super::rich_items(item)?.read(item, 0)?.expect("rich item");
        let font = rich.runs()[0].font()?;
        assert!(font.bold && !font.italic);
        assert_eq!(font.size, Some(11.0));
        assert_eq!(font.name.as_deref(), Some("Calibri & Co"));
        assert_eq!(font.family, Some(2));
        let color = font.color.expect("theme color");
        assert_eq!(color.kind(), crate::style::FontColorKind::Theme(1));
        assert_eq!(color.tint().map(|tint| tint.get()), Some(-0.25));
        assert!(!rich.runs()[1].font()?.bold);

        let run = rich.run_mut(0).expect("first run");
        run.apply_font(
            &FontChange::new()
                .bold(None)
                .underline(Some(Underline::Double))
                .script(Some(Script::Superscript))
                .color(Some(FontColor::rgb(Rgb::new(0xC0, 0, 0))))
                .size(Some(14.5))?,
        )?;
        run.set_text("Z");
        let font = run.font()?;
        assert!(!font.bold);
        assert_eq!(font.underline, Some(Underline::Double));
        assert_eq!(font.script, Some(Script::Superscript));
        assert_eq!(font.size, Some(14.5));
        assert_eq!(font.family, Some(2), "an unnamed property is kept");
        assert_eq!(font.name.as_deref(), Some("Calibri & Co"));
        let mut plain = RichRun::new("C");
        plain.apply_font(&FontChange::new().italic(Some(true)))?;
        rich.insert_run(2, plain)?;
        assert!(rich.insert_run(9, RichRun::new("x")).is_err());
        assert_eq!(rich.remove_run(1)?.text(), "B");
        assert_eq!(rich.text(), "ZC");

        let mut edit = rich_workbook()?.edit()?;
        edit.sheet("Sheet1")?
            .expect("worksheet")
            .set_rich_text("C3", rich.clone())?;
        let bytes = edit.commit()?.into_package().to_bytes()?;
        let reopened = Package::from_bytes(&bytes)?;
        let read = reopened
            .workbook()
            .sheet("Sheet1")?
            .expect("worksheet")
            .rich_text("C3")?
            .expect("runs");
        assert_eq!(read, rich);
        // The source-backed worksheet reads the same runs.
        let source = crate::SourceBackedWorkbook::from_reader(std::io::Cursor::new(bytes))?;
        let sheet = source.sheet("Sheet1")?.expect("worksheet");
        assert_eq!(sheet.rich_text("C3")?, Some(rich));
        assert_eq!(
            sheet.rich_text("A1")?.map(|rich| rich.text()),
            Some("x".to_owned())
        );
        assert_eq!(sheet.rich_text("Z9")?, None);
        // Removing every property leaves an unformatted run.
        let mut run = RichRun::new("y");
        run.apply_font(&FontChange::new().bold(Some(true)))?;
        assert!(run.is_formatted());
        run.apply_font(&FontChange::new().bold(None))?;
        assert!(!run.is_formatted());
        Ok(())
    }
}

//! Private selector-to-storage handoff for focused Keynote table reads.
//!
//! The public semantic read is assembled by this package owner once the
//! shared sidecar decoders have resolved text, formulas, errors, rich text,
//! and comments.  This module owns only the Keynote-specific part of that
//! handoff: proving the selected model/DataStore route, collecting tile
//! references, and resolving archive messages without retaining native
//! objects in the result.

use std::cell::Cell as FlagCell;
use std::collections::HashMap;
use std::fmt;
use std::fmt::Write as _;

use litchi_core::Position;
use litchi_iwa_codecs::table::formula as numbers_formula_codec;
use litchi_iwa_codecs::text::annotation_author as annotation_author_codec;
use litchi_iwa_codecs::text::comment_storage as comment_storage_codec;
use litchi_iwa_common::WireLimits;
use litchi_iwa_common::formula::render::FormulaRenderBudget;
use litchi_iwa_common::table::coordinate::At;
use litchi_iwa_common::table::model::{Cell, Dimensions, Table};
use litchi_iwa_common::table::read::{
    CellComment, Comment, CommentAuthor, CommentReply, TableRead,
};
use litchi_iwa_common::wire::{WireDescent, preflight_wire_tree};
use litchi_iwa_core::RawMessage;
use litchi_iwa_protos::numbers_table_cell_storage_codec as storage;
use litchi_numbers_wire::Limits as NumbersWireLimits;
use litchi_numbers_wire::formula_envelope;
use litchi_numbers_wire::formula_names;
use litchi_numbers_wire::formula_render::{
    FormulaCategoryId, FormulaEventRenderBudget, FormulaTablePrefix, ReferenceResolver,
};
use litchi_numbers_wire::table_cells::{self as wire_cells, CellValueSink, TableCellReadBudget};
use litchi_numbers_wire::table_data_list;
use litchi_numbers_wire::table_sidecars::{
    self as sidecars, CellSidecarResolver, SidecarAllocation, SidecarIssue, SidecarKind,
    SidecarReadBudget, SidecarReference, SidecarTables,
};
use std::mem::size_of;
use thiserror::Error as ThisError;

use super::slide_table_core as core;
use super::{Package, STORAGE_MESSAGE_TYPE};
use crate::{SlideSelector, slide::table::TableSelector};

/// One source-backed model/DataStore selection owned by a focused Keynote
/// table read.
///
/// The snapshots borrow the package's immutable archive bytes.  The target
/// retains the graph proof and is never exposed through the semantic API.
#[derive(Debug)]
pub(crate) struct SelectedSlideTableStorage<'source> {
    model: storage::TableModelSnapshot<'source>,
    data_store: storage::DataStoreSnapshot<'source>,
    tile_size: u32,
    tiles: Vec<wire_cells::TileReference>,
    limits: NumbersWireLimits,
}

impl<'source> SelectedSlideTableStorage<'source> {
    #[must_use]
    pub(crate) fn model(&self) -> storage::TableModelSnapshot<'source> {
        self.model
    }

    #[must_use]
    pub(crate) fn data_store(&self) -> storage::DataStoreSnapshot<'source> {
        self.data_store
    }

    /// Borrow the validated sparse tile routes for a focused table writer.
    pub(crate) fn tiles(&self) -> &[wire_cells::TileReference] {
        &self.tiles
    }

    #[must_use]
    pub(crate) fn dimensions(&self) -> wire_cells::TableDimensions {
        wire_cells::TableDimensions::new(
            self.model.number_of_rows(),
            self.model.number_of_columns(),
            self.tile_size,
        )
    }

    /// Walk the selected tiles through the shared borrowed reader.
    pub(crate) fn read_into<Budget, Sink, Resolve>(
        &self,
        resolve_tile: Resolve,
        cache: Option<&mut wire_cells::TileCache<'source>>,
        budget: &mut Budget,
        sink: &mut Sink,
    ) -> Result<wire_cells::TableCellReadReport, Budget::Error>
    where
        Budget: TableCellReadBudget,
        Sink: CellValueSink<Budget>,
        Resolve: FnMut(u64, &mut Budget) -> Result<Option<NativeMessages<'source>>, Budget::Error>,
    {
        if cache.is_none() {
            return wire_cells::read_table_cells(
                self.dimensions(),
                &self.limits,
                self.tiles.iter().copied(),
                resolve_tile,
                budget,
                sink,
            );
        }
        wire_cells::read_table_cells_cached(
            self.dimensions(),
            &self.limits,
            self.tiles.iter().copied(),
            resolve_tile,
            budget,
            sink,
            cache,
        )
    }
}

/// Select and strictly decode one Keynote table's model/DataStore envelope.
///
/// Tile payloads and sidecar objects remain unresolved.  Their object
/// identities are retained only in this private source-backed value until the
/// shared cell and sidecar readers consume them under the same package budget.
pub(crate) fn selected_slide_table_storage<'source>(
    package: &'source Package,
    slide: SlideSelector<'_>,
    table: TableSelector,
    budget: &mut core::Budget,
) -> core::Result<SelectedSlideTableStorage<'source>> {
    select_storage(
        package,
        slide,
        table,
        budget,
        core::SlideMetadata::EditTarget,
    )
}

fn select_storage<'source>(
    package: &'source Package,
    slide: SlideSelector<'_>,
    table: TableSelector,
    budget: &mut core::Budget,
    usage: core::SlideMetadata,
) -> core::Result<SelectedSlideTableStorage<'source>> {
    let target = core::select_physical_table(package, slide, table, budget, usage)?;
    let payload = core::model_payload(package, &target)?;
    let selected = table_storage(package, payload, budget, false)?;
    if selected.model().number_of_rows() != target.rows
        || selected.model().number_of_columns() != target.columns
    {
        return Err(core::Error::InvalidSource);
    }
    Ok(selected)
}

fn table_storage<'a>(
    package: &Package,
    payload: &'a [u8],
    budget: &mut core::Budget,
    presentation: bool,
) -> core::Result<SelectedSlideTableStorage<'a>> {
    let options = budget.storage_codec_options(package)?;
    let mut routes = TileRoutes::default();
    let (projection, report) =
        storage::decode_table_model_with_data_store_and_visitor(payload, options, &mut routes)
            .map_err(core::storage_failure)?;
    budget.storage_codec_report(report)?;

    if presentation {
        // The model catalog and the storage ownership walk each follow
        // their own references. Both can use the validated cell snapshot.
        budget.references(report.references())?;
        budget.references(projection.store_references())?;
    }
    let model = projection.model();
    let data_store = projection.data_store();
    let tile_options = budget.storage_codec_options(package)?;
    let (tile_storage, tile_report) =
        storage::decode_tile_storage_with_report(data_store.tiles(), tile_options)
            .map_err(core::storage_failure)?;
    budget.storage_codec_report(tile_report)?;
    // The shared iterator requires a nonzero stride even for zero tiles.
    // No coordinates are resolved in that case. Never infer a stride for
    // a physical tile route.
    let tile_size = match tile_storage.tile_size() {
        Some(size) if size != 0 => size,
        _ if routes.values.is_empty() => 1,
        _ => return Err(core::Error::InvalidSource),
    };

    let tile_count = usize::try_from(model.number_of_rows())
        .map_err(|_| core::Error::InvalidSource)?
        .checked_add(
            usize::try_from(tile_size)
                .map_err(|_| core::Error::InvalidSource)?
                .saturating_sub(1),
        )
        .and_then(|value| value.checked_div(usize::try_from(tile_size).ok()?))
        .ok_or(core::Error::InvalidSource)?;
    // A valid table may have no tile references when it has no rows or when
    // every addressable cell is absent from native sparse storage.  The
    // shared reader treats that as an empty semantic result; only routes that
    // cannot fit the selected tile grid are malformed.
    if routes.values.len() > tile_count {
        return Err(core::Error::InvalidSource);
    }
    for tile in &routes.values {
        if presentation {
            // The package index has already established unique ownership.
            budget.work(1)?;
            package
                .object(tile.object_id())
                .ok_or(core::Error::InvalidSource)?;
        } else {
            let _ = core::locate_object(package, tile.object_id())?;
            core::ensure_unique_identity(package, tile.object_id(), budget)?;
        }
    }
    budget.allocations(routes.values.len())?;
    budget.retained(
        routes
            .values
            .len()
            .checked_mul(size_of::<wire_cells::TileReference>())
            .ok_or(core::Error::InvalidSource)?,
    )?;

    let limits = package
        .semantic_wire_limits()
        .map_err(|_error| core::Error::InvalidSource)?;
    let limits = NumbersWireLimits::from_wire_limits(limits);

    Ok(SelectedSlideTableStorage {
        model,
        data_store,
        tile_size,
        tiles: routes.values,
        limits,
    })
}

#[derive(Default)]
struct TileRoutes {
    values: Vec<wire_cells::TileReference>,
    tiles: std::collections::HashSet<u32>,
    objects: std::collections::HashSet<u64>,
}

impl storage::StorageVisitor for TileRoutes {
    fn visit_tile_reference(
        &mut self,
        record: storage::TileReferenceRecord<'_>,
    ) -> Result<(), storage::DecodeError> {
        let object_id = record.reference().identifier();
        self.tiles
            .try_reserve(1)
            .map_err(|_| storage::DecodeError::allocation(1))?;
        self.objects
            .try_reserve(1)
            .map_err(|_| storage::DecodeError::allocation(1))?;
        if object_id == 0 || !self.tiles.insert(record.tile_id()) || !self.objects.insert(object_id)
        {
            return Err(storage::DecodeError::invalid_visitor_result());
        }
        self.values
            .try_reserve(1)
            .map_err(|_| storage::DecodeError::allocation(1))?;
        self.values
            .push(wire_cells::TileReference::new(record.tile_id(), object_id));
        Ok(())
    }
}

/// Borrowed messages from one archive object.
pub(crate) struct NativeMessages<'source> {
    messages: &'source [RawMessage],
}

impl<'source> IntoIterator for NativeMessages<'source> {
    type Item = wire_cells::Message<'source>;
    type IntoIter = NativeMessageIter<'source>;

    fn into_iter(self) -> Self::IntoIter {
        NativeMessageIter {
            messages: self.messages.iter(),
        }
    }
}

pub(crate) struct NativeMessageIter<'source> {
    messages: std::slice::Iter<'source, RawMessage>,
}

impl<'source> Iterator for NativeMessageIter<'source> {
    type Item = wire_cells::Message<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        self.messages
            .next()
            .map(|message| wire_cells::Message::new(message.type_, message.data.as_slice()))
    }
}

/// Finite resources charged by a focused Keynote slide-table cell read.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
#[non_exhaustive]
pub enum LimitKind {
    /// Source bytes inspected by the selected graph and storage readers.
    InputBytes,
    /// Semantic output bytes retained by formula/rich-text rendering.
    OutputBytes,
    /// Native archive entries inspected by the package proof.
    Entries,
    /// Native entry bytes inspected by the package proof.
    EntryBytes,
    /// Aggregate native entry bytes inspected by the package proof.
    TotalBytes,
    /// Native payload objects inspected by the package proof.
    PayloadObjects,
    /// Native payload messages inspected by the package proof.
    PayloadMessages,
    /// Materialized semantic cells and sidecar records.
    PayloadItems,
    /// Native references inspected by the package proof.
    References,
    /// Wire fields inspected by a selected storage or sidecar decoder.
    WireFields,
    /// Maximum nested wire depth inspected by a selected decoder.
    WireNesting,
    /// Aggregate wire work performed by the read.
    WireWork,
    /// Fallible allocations admitted by the read.
    Allocations,
    /// Bytes retained by semantic values and sidecars.
    Retained,
    /// Temporary bytes retained by decoder staging.
    Scratch,
    /// Native components inspected by the package proof.
    Components,
}

impl fmt::Display for LimitKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(match self {
            Self::InputBytes => "input bytes",
            Self::OutputBytes => "output bytes",
            Self::Entries => "entries",
            Self::EntryBytes => "entry bytes",
            Self::TotalBytes => "total bytes",
            Self::PayloadObjects => "payload objects",
            Self::PayloadMessages => "payload messages",
            Self::PayloadItems => "payload items",
            Self::References => "references",
            Self::WireFields => "wire fields",
            Self::WireNesting => "wire nesting depth",
            Self::WireWork => "wire work",
            Self::Allocations => "allocations",
            Self::Retained => "retained bytes",
            Self::Scratch => "scratch bytes",
            Self::Components => "components",
        })
    }
}

/// Content-free semantic location for a focused slide-table cell read.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
#[non_exhaustive]
pub enum Path {
    /// The complete Keynote package.
    Package,
    /// One selected slide/table pair.
    Table { slide: Position, table: Position },
}

impl fmt::Display for Path {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Package => formatter.write_str("package"),
            Self::Table { slide, table } => {
                write!(
                    formatter,
                    "slide {} table {} cells",
                    slide.get(),
                    table.get()
                )
            },
        }
    }
}

/// Failure from a focused Keynote slide-table cell read.
#[derive(Clone, Debug, Eq, PartialEq, ThisError)]
#[non_exhaustive]
pub enum Error {
    /// The source is not a physical Keynote package.
    #[error("this Keynote source does not support focused slide-table cell reads")]
    UnsupportedSource,
    /// The selected table depends on a graph shape this reader does not own.
    #[error("the requested Keynote slide-table cell graph has an unsupported dependency")]
    UnsupportedDependency,
    /// The selected table graph is malformed or unsupported.
    #[error("the requested Keynote slide-table cell topology is unsupported")]
    UnsupportedTopology,
    /// The selector matched more than one semantic object.
    #[error("the Keynote slide-table cell selector is ambiguous")]
    AmbiguousSelector,
    /// The requested slide name is empty.
    #[error("the Keynote slide selector name cannot be empty")]
    EmptySlideName,
    /// No slide matched the requested name.
    #[error("the Keynote show has no slide matching the requested name")]
    SlideNameNotFound,
    /// No slide exists at the requested position.
    #[error("the Keynote show has no slide at position {position:?}")]
    SlidePositionNotFound { position: Position },
    /// No table exists at the requested position.
    #[error("the selected Keynote slide has no table at position {position:?}")]
    TablePositionNotFound { position: Position },
    /// The selected archive graph or payload is malformed.
    #[error("the selected Keynote slide-table cell source is invalid")]
    InvalidSource,
    /// A finite read resource ceiling was exceeded.
    #[error(
        "Keynote slide-table cells {kind} limit exceeded: observed {observed}, maximum {maximum}"
    )]
    Limit {
        /// Resource category.
        kind: LimitKind,
        /// Observed resource count.
        observed: u64,
        /// Configured resource ceiling.
        maximum: u64,
    },
    /// A bounded staging allocation failed.
    #[error("could not allocate {amount} units for the Keynote slide-table cell read")]
    Allocation { amount: usize },
}

const MAX_MATERIALIZED_CELLS: usize = 1 << 20;
const MAX_SIDECAR_ENTRIES: usize = 1_000_000;
const RICH_TEXT_PAYLOAD_MESSAGE_KIND: u32 = 6_218;
const RICH_TEXT_STORAGE_MESSAGE_KINDS: [u32; 2] = [2_001, 2_022];
const ANNOTATION_AUTHOR_MESSAGE_KIND: u32 = 212;

/// One aggregate budget adapter shared by model, tile, sidecar, and semantic
/// value reads.  The package's core budget remains the single authority for
/// limits; these local counters cover only the shared reader's cumulative
/// cell/output observations.
struct ReadBudget<'package> {
    package: &'package Package,
    budget: core::Budget,
    selected_messages: litchi_iwa_core::archive::MessageIndex<'package>,
    decoded: sidecars::DecodedSidecars,
    materialized_cells: usize,
    output_bytes: usize,
}

impl<'package> ReadBudget<'package> {
    fn new(package: &'package Package) -> Result<Self, Error> {
        Ok(Self {
            package,
            budget: core::Budget::new(package).map_err(map_core_error)?,
            selected_messages: Default::default(),
            decoded: Default::default(),
            materialized_cells: 0,
            output_bytes: 0,
        })
    }

    // Repeated cells can name one rich-text value, comment or author.
    // Index the selected message of multi-message objects once by role.
    // The source payload and all per-cell budget checks remain unchanged.
    fn messages(&mut self, id: u64, kind: u32) -> Result<NativeMessages<'package>, Error> {
        let object = self
            .package
            .object(id)
            .filter(|_| id != 0)
            .ok_or(Error::InvalidSource)?;
        let kinds: &[u32] = match kind {
            table_data_list::TABLE_DATA_LIST_MESSAGE_KIND => &[
                table_data_list::TABLE_DATA_LIST_MESSAGE_KIND,
                table_data_list::NATIVE_TABLE_DATA_LIST_MESSAGE_KIND,
            ],
            STORAGE_MESSAGE_TYPE => &RICH_TEXT_STORAGE_MESSAGE_KINDS,
            _ => std::slice::from_ref(&kind),
        };
        let selection = self
            .selected_messages
            .select(id, &object.messages, kinds)
            .map_err(|_| Error::Allocation {
                amount: object.messages.len(),
            })?;
        self.budget
            .payload_messages(selection.scanned())
            .map_err(map_core_error)?;
        if selection.scanned() > 1 {
            self.budget.allocations(1).map_err(map_core_error)?;
            self.budget
                .retained(
                    selection
                        .scanned()
                        .saturating_mul(size_of::<(u32, usize, usize)>()),
                )
                .map_err(map_core_error)?;
        }
        let messages = selection.candidates();
        Ok(NativeMessages { messages })
    }

    fn limits(&self) -> Result<WireLimits, Error> {
        let residual = self.budget.residual(self.package).map_err(map_core_error)?;
        let input = self
            .budget
            .remaining_input()
            .map_err(map_core_error)?
            .clamp(1, WireLimits::MAX_INPUT_BYTES);
        let output = self
            .budget
            .remaining_output()
            .map_err(map_core_error)?
            .clamp(1, WireLimits::MAX_OUTPUT_BYTES);
        residual
            .with_input_bytes(input)
            .and_then(|limits| limits.with_output_bytes(output))
            .map_err(map_common_wire_error)
    }

    fn storage_options(&self, source: &[u8]) -> Result<storage::DecodeOptions, Error> {
        let limits = self.limits()?;
        let input = source.len().max(1);
        if input > limits.max_input_bytes() {
            return Err(limit_error(
                LimitKind::InputBytes,
                input,
                limits.max_input_bytes(),
            ));
        }
        let references = self.budget.remaining_references().map_err(map_core_error)?;
        Ok(storage::DecodeOptions::new(
            input,
            limits.max_fields().max(1),
            limits.max_rewrite_work().max(1),
            u32::try_from(limits.max_nesting()).unwrap_or(u32::MAX),
            references.max(1),
            limits.max_input_bytes().max(1),
        ))
    }

    fn charge_storage_report(&mut self, report: storage::DecodeReport) -> Result<(), Error> {
        self.budget
            .input(report.source_bytes())
            .map_err(map_core_error)?;
        self.budget
            .fields(report.fields())
            .map_err(map_core_error)?;
        self.budget
            .work(report.work_bytes())
            .map_err(map_core_error)?;
        self.budget
            .references(report.references())
            .map_err(map_core_error)?;
        self.budget
            .nesting(report.max_depth() as usize)
            .map_err(map_core_error)
    }

    fn charge_budget_report(
        &mut self,
        fields: usize,
        work: usize,
        references: usize,
        depth: usize,
    ) -> Result<(), Error> {
        self.budget.fields(fields).map_err(map_core_error)?;
        self.budget.work(work).map_err(map_core_error)?;
        self.budget.references(references).map_err(map_core_error)?;
        self.budget.nesting(depth).map_err(map_core_error)
    }

    fn charge_text(&mut self, amount: usize) -> Result<(), Error> {
        self.budget.retained(amount).map_err(map_core_error)?;
        self.budget.output(amount).map_err(map_core_error)
    }

    fn copy_owned_text(&mut self, source: &str) -> Result<String, Error> {
        self.budget.allocations(1).map_err(map_core_error)?;
        self.budget.retained(source.len()).map_err(map_core_error)?;
        self.budget.work(source.len()).map_err(map_core_error)?;
        let mut owned = String::new();
        owned
            .try_reserve_exact(source.len())
            .map_err(|_| Error::Allocation {
                amount: source.len(),
            })?;
        owned.push_str(source);
        Ok(owned)
    }
}

impl TableCellReadBudget for ReadBudget<'_> {
    type Error = Error;

    fn storage_options(&mut self, source: &[u8]) -> Result<storage::DecodeOptions, Self::Error> {
        ReadBudget::storage_options(self, source)
    }

    fn charge_storage_report(&mut self, report: storage::DecodeReport) -> Result<(), Self::Error> {
        self.charge_storage_report(report)
    }

    fn check_materialized_cells(&mut self, observed: usize) -> Result<(), Self::Error> {
        check_materialized_cell_limit(observed)?;
        let additional = observed.saturating_sub(self.materialized_cells);
        self.budget.work(additional).map_err(map_core_error)?;
        self.materialized_cells = observed;
        Ok(())
    }

    fn charge_cell_source(&mut self, bytes: usize) -> Result<(), Self::Error> {
        self.budget.work(bytes).map_err(map_core_error)
    }

    fn charge_allocation(
        &mut self,
        _target: wire_cells::AllocationTarget,
        amount: usize,
    ) -> Result<(), Self::Error> {
        self.budget.allocations(amount).map_err(map_core_error)?;
        let bytes = amount
            .checked_mul(size_of::<u32>())
            .ok_or(Error::InvalidSource)?;
        self.budget.retained(bytes).map_err(map_core_error)
    }

    fn charge_tile_cache(&mut self, bytes: usize) -> Result<(), Self::Error> {
        self.budget.retained(bytes).map_err(map_core_error)
    }

    fn map_issue(&mut self, issue: wire_cells::TableCellIssue) -> Self::Error {
        map_table_cell_issue(issue)
    }
}

fn check_materialized_cell_limit(observed: usize) -> Result<(), Error> {
    if observed > MAX_MATERIALIZED_CELLS {
        return Err(limit_error(
            LimitKind::PayloadItems,
            observed,
            MAX_MATERIALIZED_CELLS,
        ));
    }
    Ok(())
}

impl SidecarReadBudget for ReadBudget<'_> {
    type Error = Error;

    fn list_options(
        &mut self,
        _kind: SidecarKind,
        source: &[u8],
    ) -> Result<storage::DecodeOptions, Self::Error> {
        self.storage_options(source)
    }

    fn charge_list_report(
        &mut self,
        _kind: SidecarKind,
        report: storage::DecodeReport,
    ) -> Result<(), Self::Error> {
        self.charge_storage_report(report)
    }

    fn charge_list_probe_report(
        &mut self,
        _kind: SidecarKind,
        report: storage::DecodeReport,
    ) -> Result<(), Self::Error> {
        self.budget
            .input(report.source_bytes())
            .map_err(map_core_error)?;
        self.budget
            .fields(report.fields())
            .map_err(map_core_error)?;
        self.budget
            .work(report.work_bytes())
            .map_err(map_core_error)?;
        self.budget
            .nesting(report.max_depth() as usize)
            .map_err(map_core_error)
    }

    fn charge_retained(
        &mut self,
        _kind: SidecarKind,
        target: SidecarAllocation,
        amount: usize,
    ) -> Result<(), Self::Error> {
        match target {
            SidecarAllocation::Text | SidecarAllocation::FormulaBytes => {
                self.budget.retained(amount).map_err(map_core_error)?;
            },
            SidecarAllocation::Keys
            | SidecarAllocation::Values
            | SidecarAllocation::Segments
            | SidecarAllocation::Comments => {
                self.budget.allocations(amount).map_err(map_core_error)?;
                self.budget
                    .retained(
                        amount
                            .checked_mul(size_of::<u64>())
                            .ok_or(Error::InvalidSource)?,
                    )
                    .map_err(map_core_error)?;
            },
        }
        Ok(())
    }

    fn charge_entry(
        &mut self,
        _kind: SidecarKind,
        _key: u32,
        source_bytes: usize,
    ) -> Result<(), Self::Error> {
        self.budget.work(source_bytes).map_err(map_core_error)?;
        self.budget.entries(1).map_err(map_core_error)
    }

    fn max_entries(&self, _kind: SidecarKind) -> usize {
        MAX_SIDECAR_ENTRIES.min(self.package.semantic_limits().max_references())
    }

    fn map_issue(&mut self, issue: SidecarIssue) -> Self::Error {
        map_sidecar_issue(issue)
    }

    fn comment_options(
        &mut self,
        source: &[u8],
    ) -> Result<comment_storage_codec::DecodeOptions, Self::Error> {
        let limits = self.limits()?;
        let input = source.len().max(1);
        if input > limits.max_input_bytes() {
            return Err(limit_error(
                LimitKind::InputBytes,
                input,
                limits.max_input_bytes(),
            ));
        }
        Ok(comment_storage_codec::DecodeOptions::new(
            input,
            limits.max_fields().max(1),
            limits.max_rewrite_work().max(1),
            u32::try_from(limits.max_nesting()).unwrap_or(u32::MAX),
            self.budget
                .remaining_references()
                .map_err(map_core_error)?
                .max(1),
            limits.max_input_bytes().max(1),
        ))
    }

    fn charge_comment_report(
        &mut self,
        report: comment_storage_codec::DecodeReport,
    ) -> Result<(), Self::Error> {
        self.budget
            .input(report.source_bytes())
            .map_err(map_core_error)?;
        self.charge_budget_report(
            report.fields(),
            report.work_bytes(),
            report.references(),
            report.max_depth() as usize,
        )?;
        self.budget
            .work(report.reference_bytes())
            .map_err(map_core_error)?;
        self.budget
            .work(report.text_bytes())
            .map_err(map_core_error)?;
        self.budget.work(report.replies()).map_err(map_core_error)
    }

    fn formula_options(
        &mut self,
        source: &[u8],
    ) -> Result<numbers_formula_codec::DecodeOptions, Self::Error> {
        let limits = self.limits()?;
        let input = source.len().max(1);
        if input > limits.max_input_bytes() {
            return Err(limit_error(
                LimitKind::InputBytes,
                input,
                limits.max_input_bytes(),
            ));
        }
        Ok(numbers_formula_codec::DecodeOptions::new(
            input,
            limits.max_fields().max(1),
            limits.max_rewrite_work().max(1),
            u32::try_from(limits.max_nesting()).unwrap_or(u32::MAX),
            limits.max_fields().max(1),
            limits.max_input_bytes().max(1),
        )
        .with_opaque_unknown_fields(true)
        .with_unknown_functions(true)
        .with_render_recursion_limit(u32::try_from(limits.max_nesting()).unwrap_or(u32::MAX)))
    }

    fn charge_formula_report(
        &mut self,
        report: numbers_formula_codec::DecodeReport,
    ) -> Result<(), Self::Error> {
        self.budget.input(report.bytes()).map_err(map_core_error)?;
        self.charge_budget_report(
            report.fields(),
            report.work(),
            0,
            report.max_depth() as usize,
        )?;
        self.budget
            .work(report.text_bytes())
            .map_err(map_core_error)
    }

    fn formula_envelope_limits(
        &mut self,
        source: &[u8],
    ) -> Result<formula_envelope::FormulaEnvelopeLimits, Self::Error> {
        let limits = self.limits()?;
        let input = source.len().max(1);
        if input > limits.max_input_bytes() {
            return Err(limit_error(
                LimitKind::InputBytes,
                input,
                limits.max_input_bytes(),
            ));
        }
        let max_fields = limits.max_fields();
        let max_work = limits.max_rewrite_work();
        Ok(formula_envelope::FormulaEnvelopeLimits {
            max_fields,
            // The scanner reports aggregate parent and nested payload bytes;
            // the source length is only the initial admission check. Give it
            // the residual operation budget so a valid nested envelope is
            // not rejected once recursive wire work exceeds its root length.
            max_input_bytes: limits.max_input_bytes(),
            max_work,
            // `residual` already subtracts all earlier work from these
            // ceilings, so this scan starts with a zero local base.
            base_fields: 0,
            base_work: 0,
        })
    }

    fn charge_formula_envelope_report(
        &mut self,
        report: formula_envelope::FormulaEnvelopeReport,
    ) -> Result<(), Self::Error> {
        let Some(wire) = report.wire_preflight() else {
            return Ok(());
        };
        self.budget.fields(wire.fields()).map_err(map_core_error)?;
        self.budget
            .work(wire.scanned_bytes())
            .map_err(map_core_error)?;
        self.budget
            .nesting(wire.max_depth())
            .map_err(map_core_error)
    }

    fn retain_formula_envelope_cost(
        &mut self,
        cost: formula_envelope::AttemptedFormulaEnvelopeCost,
    ) {
        let _ = self.budget.input(cost.work());
        let _ = self.budget.fields(cost.fields());
        let _ = self.budget.work(cost.work());
    }

    fn map_formula_envelope_error(&mut self, error: litchi_iwa_common::Error) -> Self::Error {
        map_common_wire_error(error)
    }
}

impl FormulaRenderBudget for ReadBudget<'_> {
    type Error = Error;

    fn output_limit(&self, observed: usize) -> Self::Error {
        limit_error(
            LimitKind::OutputBytes,
            observed,
            self.package.limits().max_total_bytes() as usize,
        )
    }

    fn allocation(&self, _resource: &'static str, amount: usize) -> Self::Error {
        Error::Allocation { amount }
    }

    fn invalid(&self, _message: &'static str) -> Self::Error {
        Error::InvalidSource
    }

    fn check(&self, amount: usize) -> Result<(), Self::Error> {
        let remaining = self.budget.remaining_output().map_err(map_core_error)?;
        if amount > remaining {
            let observed = self
                .output_bytes
                .checked_add(amount)
                .ok_or_else(|| self.output_limit(usize::MAX))?;
            return Err(self.output_limit(observed));
        }
        Ok(())
    }

    fn check_structure(&self, nodes: usize, parts: usize) -> Result<(), Self::Error> {
        let maximum = self.budget.remaining_work().map_err(map_core_error)?;
        if nodes > maximum || parts > maximum {
            return Err(limit_error(LimitKind::WireWork, nodes.max(parts), maximum));
        }
        Ok(())
    }

    fn charge(&mut self, amount: usize) -> Result<(), Self::Error> {
        self.check(amount)?;
        self.budget.output(amount).map_err(map_core_error)?;
        self.output_bytes = self
            .output_bytes
            .checked_add(amount)
            .ok_or(Error::InvalidSource)?;
        Ok(())
    }
}

impl FormulaEventRenderBudget for ReadBudget<'_> {
    fn check_render_depth(&self, depth: usize) -> Result<(), Self::Error> {
        let maximum = self.limits()?.max_nesting();
        if depth > maximum {
            return Err(limit_error(LimitKind::WireNesting, depth, maximum));
        }
        Ok(())
    }

    fn parse_error(&self, _message: String) -> Self::Error {
        Error::InvalidSource
    }

    fn invalid_format(&self, _message: String) -> Self::Error {
        Error::InvalidSource
    }
}

/// Bounded formula names resolved from rooted Keynote slide tables.
///
/// A formula owner points at a native `TableInfo` object.  The table-name
/// catalog is built from the same slide-owned graph proof as table selection;
/// owner records and category nodes are then projected by the shared borrowed
/// wire readers.  Unknown identities remain a hard error after rendering so a
/// renderer compatibility fallback cannot become semantic data.
struct FormulaNameResolver {
    table_names: Vec<Box<str>>,
    owners: HashMap<[u32; 4], usize>,
    categories: HashMap<[u64; 2], Box<str>>,
    unresolved_table: FlagCell<bool>,
    unresolved_category: FlagCell<bool>,
}

impl FormulaNameResolver {
    fn has_unresolved_reference(&self) -> bool {
        self.unresolved_table.get() || self.unresolved_category.get()
    }
}

impl ReferenceResolver for FormulaNameResolver {
    fn table_prefix(
        &self,
        _id: &numbers_formula_codec::FormulaRenderCfuuid,
    ) -> Option<FormulaTablePrefix<'_>> {
        // Keynote has no proven sheet prefix in this focused profile.  Keep
        // the prefix unresolved so a renderer fallback cannot invent one.
        self.unresolved_table.set(true);
        None
    }

    fn table_only_name(&self, id: &numbers_formula_codec::FormulaRenderCfuuid) -> Option<&str> {
        let key = match (id.word0, id.word1, id.word2, id.word3) {
            (Some(word0), Some(word1), Some(word2), Some(word3)) => [word0, word1, word2, word3],
            _ => {
                self.unresolved_table.set(true);
                return None;
            },
        };
        let Some(index) = self.owners.get(&key).copied() else {
            self.unresolved_table.set(true);
            return None;
        };
        let Some(name) = self.table_names.get(index) else {
            self.unresolved_table.set(true);
            return None;
        };
        Some(name)
    }

    fn category_name(&self, id: FormulaCategoryId) -> Option<&str> {
        if let Some(name) = self.categories.get(&[id.lower, id.upper]) {
            return Some(name);
        }
        if id.lower == 1 && id.upper == 0 {
            return Some("Grand Total");
        }
        self.unresolved_category.set(true);
        None
    }

    fn function_name(&self, index: u32) -> Option<&str> {
        litchi_numbers_wire::function_map::function_name(index)
    }
}

const FORMULA_OWNER_MESSAGE_KIND: u32 = 4_008;
const FORMULA_CATEGORY_MESSAGE_KIND: u32 = 6_383;

impl FormulaNameResolver {
    fn build(package: &Package, budget: &mut ReadBudget<'_>) -> Result<Self, Error> {
        let rooted =
            core::rooted_table_name_catalog(package, &mut budget.budget).map_err(map_core_error)?;
        Self::from_catalog(package, budget, rooted)
    }

    fn from_catalog(
        package: &Package,
        budget: &mut ReadBudget<'_>,
        rooted: Vec<core::RootedTableName>,
    ) -> Result<Self, Error> {
        let target_count = rooted.len();
        let mut table_names = Vec::new();
        if target_count != 0 {
            budget.budget.allocations(1).map_err(map_core_error)?;
            budget
                .budget
                .retained(
                    target_count
                        .checked_mul(size_of::<Box<str>>())
                        .ok_or(Error::InvalidSource)?,
                )
                .map_err(map_core_error)?;
            table_names
                .try_reserve_exact(target_count)
                .map_err(|_| Error::Allocation {
                    amount: target_count,
                })?;
        }
        let mut table_indices = HashMap::new();
        if target_count != 0 {
            budget.budget.allocations(1).map_err(map_core_error)?;
            budget
                .budget
                .retained(
                    target_count
                        .checked_mul(size_of::<(u64, usize)>())
                        .ok_or(Error::InvalidSource)?,
                )
                .map_err(map_core_error)?;
            table_indices
                .try_reserve(target_count)
                .map_err(|_| Error::Allocation {
                    amount: target_count,
                })?;
        }
        for table in rooted {
            let index = table_names.len();
            if table_indices
                .insert(table.table_info_identifier, index)
                .is_some()
            {
                return Err(Error::InvalidSource);
            }
            table_names.push(table.name);
        }

        let mut owners = HashMap::new();
        let mut categories = HashMap::new();
        for component in package.state.source.components().iter() {
            budget.budget.components(1).map_err(map_core_error)?;
            for object in &component.archive().objects {
                budget.budget.payload_objects(1).map_err(map_core_error)?;
                for message in &object.messages {
                    budget.budget.payload_messages(1).map_err(map_core_error)?;
                    let work = message
                        .data
                        .len()
                        .checked_add(1)
                        .ok_or(Error::InvalidSource)?;
                    budget.budget.work(work).map_err(map_core_error)?;
                    if message.type_ == FORMULA_CATEGORY_MESSAGE_KIND {
                        read_formula_categories(&message.data, &mut categories, budget)?;
                    }
                    if message.type_ != FORMULA_OWNER_MESSAGE_KIND {
                        continue;
                    }
                    let limits = formula_name_wire_limits(budget, message.data.len())?;
                    let projection = match formula_names::read_formula_owner_dependencies(
                        &message.data,
                        formula_names::ReadLimits { wire: limits },
                    ) {
                        Ok(projection) => {
                            charge_formula_name_report(
                                budget,
                                projection.report().input_bytes(),
                                projection.report().fields(),
                                projection.report().work(),
                            )?;
                            projection
                        },
                        Err(failure) => {
                            let attempted = failure.attempted();
                            charge_formula_name_report(
                                budget,
                                attempted.input_bytes,
                                attempted.fields,
                                attempted.work,
                            )?;
                            if matches!(
                                failure.error(),
                                litchi_iwa_common::Error::LimitExceeded { .. }
                            ) {
                                return Err(map_common_wire_error(failure.error().clone()));
                            }
                            continue;
                        },
                    };
                    let Some(&table_index) = table_indices.get(&projection.table_info_ref()) else {
                        continue;
                    };
                    budget.budget.allocations(1).map_err(map_core_error)?;
                    budget
                        .budget
                        .retained(size_of::<([u32; 4], usize)>())
                        .map_err(map_core_error)?;
                    owners
                        .try_reserve(1)
                        .map_err(|_| Error::Allocation { amount: 1 })?;
                    if owners
                        .insert(projection.cfuuid_words(), table_index)
                        .is_some()
                    {
                        return Err(Error::InvalidSource);
                    }
                }
            }
        }

        Ok(Self {
            table_names,
            owners,
            categories,
            unresolved_table: FlagCell::new(false),
            unresolved_category: FlagCell::new(false),
        })
    }
}

fn formula_name_wire_limits(
    budget: &ReadBudget<'_>,
    source_len: usize,
) -> Result<WireLimits, Error> {
    let limits = budget.limits()?;
    let fields = limits.max_fields();
    let work = limits.max_rewrite_work();
    if fields == 0 {
        return Err(limit_error(LimitKind::WireFields, 1, fields));
    }
    if work == 0 {
        return Err(limit_error(LimitKind::WireWork, 1, work));
    }
    // The remaining work budget can exceed the input ceiling; only the
    // payload itself must fit, and nested scanning stays within the ceiling.
    if source_len > limits.max_input_bytes() {
        return Err(limit_error(
            LimitKind::InputBytes,
            source_len,
            limits.max_input_bytes(),
        ));
    }
    let input = work.max(source_len).min(limits.max_input_bytes());
    WireLimits::default()
        .with_input_bytes(input.max(1))
        .and_then(|value| value.with_fields(fields.clamp(1, WireLimits::MAX_FIELDS)))
        .and_then(|value| value.with_nesting(limits.max_nesting().min(WireLimits::MAX_NESTING)))
        .and_then(|value| value.with_rewrite_work(work.clamp(1, WireLimits::MAX_REWRITE_WORK)))
        .map_err(map_common_wire_error)
}

fn charge_formula_name_report(
    budget: &mut ReadBudget<'_>,
    input_bytes: usize,
    fields: usize,
    work: usize,
) -> Result<(), Error> {
    budget.budget.input(input_bytes).map_err(map_core_error)?;
    budget.charge_budget_report(fields, work, 0, 0)
}

fn read_formula_categories(
    source: &[u8],
    categories: &mut HashMap<[u64; 2], Box<str>>,
    budget: &mut ReadBudget<'_>,
) -> Result<(), Error> {
    let limits = formula_name_wire_limits(budget, source.len())?;
    let category_limits = formula_names::CategoryReadLimits {
        wire: limits,
        max_nodes: limits.max_fields().clamp(1, WireLimits::MAX_FIELDS),
    };
    let projection = match formula_names::read_formula_category_names(source, category_limits) {
        Ok(projection) => {
            charge_formula_name_report(
                budget,
                projection.report.input_bytes(),
                projection.report.fields(),
                projection.report.work(),
            )?;
            projection
        },
        Err(failure) => {
            let attempted = failure.attempted();
            charge_formula_name_report(
                budget,
                attempted.input_bytes,
                attempted.fields,
                attempted.work,
            )?;
            if matches!(
                failure.error(),
                litchi_iwa_common::Error::LimitExceeded { .. }
            ) {
                return Err(map_common_wire_error(failure.error().clone()));
            }
            return Ok(());
        },
    };
    if projection.entries.is_empty() {
        return Ok(());
    }
    budget.budget.allocations(1).map_err(map_core_error)?;
    budget
        .budget
        .retained(
            projection
                .entries
                .len()
                .checked_mul(size_of::<([u64; 2], Box<str>)>())
                .ok_or(Error::InvalidSource)?,
        )
        .map_err(map_core_error)?;
    categories
        .try_reserve(projection.entries.len())
        .map_err(|_| Error::Allocation {
            amount: projection.entries.len(),
        })?;
    for entry in projection.entries {
        let reserve = entry.label().formatted_len();
        budget.budget.work(reserve).map_err(map_core_error)?;
        budget.budget.allocations(1).map_err(map_core_error)?;
        budget.budget.retained(reserve).map_err(map_core_error)?;
        let mut label = String::new();
        label
            .try_reserve_exact(reserve)
            .map_err(|_| Error::Allocation { amount: reserve })?;
        write!(&mut label, "{}", entry.label()).map_err(|_| Error::InvalidSource)?;
        if categories
            .insert(entry.id(), label.into_boxed_str())
            .is_some()
        {
            return Err(Error::InvalidSource);
        }
    }
    Ok(())
}

fn read_sidecars(
    data_store: storage::DataStoreSnapshot<'_>,
    budget: &mut ReadBudget<'_>,
) -> Result<SidecarTables, Error> {
    let mut tables = SidecarTables::new();
    let required = [
        (SidecarKind::Strings, data_store.string_table().identifier()),
        (
            SidecarKind::Formulas,
            data_store.formula_table().identifier(),
        ),
    ];
    for (kind, identifier) in required {
        let list = read_one_sidecar(kind, identifier, budget)?;
        tables
            .insert(list)
            .map_err(|issue| SidecarReadBudget::map_issue(budget, issue))?;
    }
    for (kind, reference) in [
        (SidecarKind::FormulaErrors, data_store.formula_error_table()),
        (SidecarKind::RichTextPayloads, data_store.rich_text_table()),
        (SidecarKind::Comments, data_store.comment_storage_table()),
    ] {
        let Some(reference) = reference else {
            continue;
        };
        let list = read_one_sidecar(kind, reference.identifier(), budget)?;
        tables
            .insert(list)
            .map_err(|issue| SidecarReadBudget::map_issue(budget, issue))?;
    }
    Ok(tables)
}

fn read_one_sidecar(
    kind: SidecarKind,
    identifier: u64,
    budget: &mut ReadBudget<'_>,
) -> Result<sidecars::SidecarList, Error> {
    if let Some(list) = budget.decoded.lists.get(&(identifier, kind)) {
        return Ok(list.clone());
    }
    let root = budget.messages(identifier, table_data_list::TABLE_DATA_LIST_MESSAGE_KIND)?;
    let list = sidecars::read_sidecar_list(
        kind,
        identifier,
        root,
        |segment_id, sidecar_budget| {
            sidecar_budget
                .messages(
                    segment_id,
                    table_data_list::TABLE_DATA_LIST_SEGMENT_MESSAGE_KIND,
                )
                .map(Some)
        },
        budget,
    )?;
    budget
        .decoded
        .lists
        .try_reserve(1)
        .map_err(|_| Error::Allocation { amount: 1 })?;
    budget
        .decoded
        .lists
        .insert((identifier, kind), list.clone());
    Ok(list)
}

struct KeynoteCellSink<'sidecars, 'names> {
    table: litchi_iwa_common::table::model::Builder,
    comments: Vec<CellComment>,
    sidecars: &'sidecars SidecarTables,
    formula_names: Option<&'names FormulaNameResolver>,
    rows: u32,
    columns: u32,
}

impl<'sidecars, 'names> KeynoteCellSink<'sidecars, 'names> {
    fn new(
        name: String,
        dimensions: Dimensions,
        sidecars: &'sidecars SidecarTables,
        formula_names: Option<&'names FormulaNameResolver>,
    ) -> Self {
        Self {
            table: litchi_iwa_common::table::model::Builder::new(name, dimensions),
            comments: Vec::new(),
            sidecars,
            formula_names,
            rows: dimensions.rows(),
            columns: dimensions.columns(),
        }
    }

    fn finish(self) -> Result<TableRead, Error> {
        let table = self.table.finish().map_err(map_common_table_error)?;
        TableRead::try_from_owned_parts(table, self.comments).map_err(map_common_table_error)
    }
}

impl CellValueSink<ReadBudget<'_>> for KeynoteCellSink<'_, '_> {
    fn visit_cell(
        &mut self,
        cell: wire_cells::CellSource<'_>,
        budget: &mut ReadBudget<'_>,
    ) -> Result<(), Error> {
        budget.budget.allocations(1).map_err(map_core_error)?;
        budget
            .budget
            .retained(size_of::<Cell>())
            .map_err(map_core_error)?;
        let mut resolver = KeynoteCellSidecarResolver {
            budget,
            formula_names: self.formula_names,
            rows: self.rows,
            columns: self.columns,
        };
        let (stored, comment) = self.sidecars.materialize_stored_cell(cell, &mut resolver)?;
        self.table
            .push(stored)
            .map_err(|error| map_common_table_error(error.into_parts().0))?;
        if let Some(comment) = comment {
            budget.budget.allocations(1).map_err(map_core_error)?;
            budget
                .budget
                .retained(size_of::<CellComment>())
                .map_err(map_core_error)?;
            self.comments
                .try_reserve(1)
                .map_err(|_| Error::Allocation {
                    amount: self.comments.len().saturating_add(1),
                })?;
            self.comments.push(CellComment::new(
                At::new(cell.row(), cell.column()),
                comment,
            ));
        }
        Ok(())
    }
}

struct KeynoteCellSidecarResolver<'package, 'budget, 'names> {
    budget: &'budget mut ReadBudget<'package>,
    formula_names: Option<&'names FormulaNameResolver>,
    rows: u32,
    columns: u32,
}

impl<'package, 'budget, 'names> KeynoteCellSidecarResolver<'package, 'budget, 'names> {
    fn canonical_message<'source>(
        messages: NativeMessages<'source>,
        kind: u32,
    ) -> Result<&'source [u8], Error> {
        let mut payload = None;
        for message in messages {
            if message.kind != kind {
                continue;
            }
            if payload.replace(message.data).is_some() {
                return Err(Error::InvalidSource);
            }
        }
        payload.ok_or(Error::InvalidSource)
    }

    fn canonical_message_kinds<'source>(
        messages: NativeMessages<'source>,
        kinds: &[u32; 2],
    ) -> Result<&'source [u8], Error> {
        let mut payload = None;
        for message in messages {
            if !kinds.contains(&message.kind) {
                continue;
            }
            if payload.replace(message.data).is_some() {
                return Err(Error::InvalidSource);
            }
        }
        payload.ok_or(Error::InvalidSource)
    }

    fn resolve_object_payload(
        &mut self,
        reference: SidecarReference,
        kind: u32,
    ) -> Result<&'package [u8], Error> {
        let messages = self.budget.messages(reference.identifier(), kind)?;
        Self::canonical_message(messages, kind)
    }

    fn read_author(&mut self, reference: SidecarReference) -> Result<CommentAuthor, Error> {
        let id = reference.identifier();
        let author = if let Some(value) = self.budget.decoded.authors.get(&id) {
            std::sync::Arc::clone(value)
        } else {
            let value = std::sync::Arc::new(self.decode_author(reference)?);
            self.budget
                .decoded
                .authors
                .try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1 })?;
            self.budget
                .decoded
                .authors
                .insert(id, std::sync::Arc::clone(&value));
            value
        };
        let bytes = author
            .display_name()
            .map_or(0, str::len)
            .saturating_add(author.public_id().map_or(0, str::len));
        self.budget.charge_text(bytes)?;
        CommentAuthor::try_new(author.display_name(), author.public_id())
            .map_err(map_common_table_error)
    }

    fn decode_author(&mut self, reference: SidecarReference) -> Result<CommentAuthor, Error> {
        let payload = self.resolve_object_payload(reference, ANNOTATION_AUTHOR_MESSAGE_KIND)?;
        let limits = self.budget.limits()?;
        let bytes = payload.len().max(1);
        if bytes > limits.max_input_bytes() {
            return Err(limit_error(
                LimitKind::InputBytes,
                bytes,
                limits.max_input_bytes(),
            ));
        }
        let fields = limits.max_fields().max(1);
        let work = limits.max_rewrite_work().max(1);
        let options = annotation_author_codec::DecodeOptions::new(
            bytes,
            fields,
            work,
            u32::try_from(limits.max_nesting()).unwrap_or(u32::MAX),
            self.budget
                .budget
                .remaining_references()
                .map_err(map_core_error)?
                .max(1),
            limits.max_input_bytes().max(1),
            self.budget
                .budget
                .remaining_allocations()
                .map_err(map_core_error)?
                .max(1),
        );
        let (snapshot, report) =
            annotation_author_codec::decode_annotation_author_with_report(payload, options)
                .map_err(map_author_decode_error)?;
        self.budget
            .budget
            .input(report.source_bytes())
            .map_err(map_core_error)?;
        self.budget.charge_budget_report(
            report.fields(),
            report.work_bytes(),
            report.references(),
            report.max_depth() as usize,
        )?;
        self.budget
            .budget
            .allocations(report.allocations())
            .map_err(map_core_error)?;
        self.budget.charge_text(report.text_bytes())?;
        let owned_strings = usize::from(snapshot.name().is_some_and(|value| !value.is_empty()))
            + usize::from(snapshot.public_id().is_some_and(|value| !value.is_empty()));
        self.budget
            .budget
            .allocations(owned_strings)
            .map_err(map_core_error)?;
        CommentAuthor::try_new(snapshot.name(), snapshot.public_id())
            .map_err(map_common_table_error)
    }

    fn comment_storage(
        &mut self,
        reference: SidecarReference,
    ) -> Result<std::sync::Arc<sidecars::CommentStorage>, Error> {
        let id = reference.identifier();
        let value = if let Some(value) = self.budget.decoded.comments.get(&id) {
            std::sync::Arc::clone(value)
        } else {
            let messages = self.budget.messages(
                reference.identifier(),
                sidecars::COMMENT_STORAGE_MESSAGE_KIND,
            )?;
            let storage = sidecars::read_comment_storage(reference, messages, &mut *self.budget)?;
            let value = std::sync::Arc::new(storage);
            self.budget
                .decoded
                .comments
                .try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1 })?;
            self.budget
                .decoded
                .comments
                .insert(id, std::sync::Arc::clone(&value));
            value
        };
        let references = value.replies().len() + usize::from(value.author_reference().is_some());
        self.budget
            .budget
            .references(references)
            .map_err(map_core_error)?;
        self.budget.charge_text(value.text().len())?;
        Ok(value)
    }

    fn read_reply(&mut self, reference: SidecarReference) -> Result<CommentReply, Error> {
        let storage = self.comment_storage(reference)?;
        let text = Box::<str>::from(storage.text());
        let timestamp = storage.creation_timestamp();
        let author_reference = storage.author_reference();
        let replies = storage.replies();
        if !replies.is_empty() {
            return Err(Error::UnsupportedDependency);
        }
        let author = author_reference
            .map(|reference| self.read_author(reference))
            .transpose()?;
        Ok(CommentReply::from_owned_parts(text, timestamp, author))
    }
}

impl CellSidecarResolver for KeynoteCellSidecarResolver<'_, '_, '_> {
    type Error = Error;

    fn rich_text(&mut self, reference: SidecarReference) -> Result<String, Self::Error> {
        let id = reference.identifier();
        let storage_identifier = if let Some(&storage) = self.budget.decoded.payloads.get(&id) {
            storage
        } else {
            let payload = self.resolve_object_payload(reference, RICH_TEXT_PAYLOAD_MESSAGE_KIND)?;
            let limits = self.budget.limits()?;
            let (storage_identifier, report) = preflight_rich_text_payload(payload, limits)?;
            self.budget.charge_budget_report(
                report.fields(),
                report.scanned_bytes(),
                0,
                report.max_depth(),
            )?;
            self.budget
                .decoded
                .payloads
                .try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1 })?;
            self.budget.decoded.payloads.insert(id, storage_identifier);
            storage_identifier
        };
        let value = if let Some(value) = self.budget.decoded.text.get(&storage_identifier) {
            std::sync::Arc::clone(value)
        } else {
            let limits = self.budget.limits()?;
            let storage_reference =
                SidecarReference::new(storage_identifier).ok_or(Error::InvalidSource)?;
            let messages = self
                .budget
                .messages(storage_reference.identifier(), STORAGE_MESSAGE_TYPE)?;
            let storage_payload =
                Self::canonical_message_kinds(messages, &RICH_TEXT_STORAGE_MESSAGE_KINDS)?;
            self.budget
                .budget
                .work(storage_payload.len())
                .map_err(map_core_error)?;
            let text_limits = litchi_iwa_text_wire::Limits::new(
                storage_payload.len().max(1),
                limits.max_fields().max(1),
                limits.max_fields().max(1),
                limits.max_rewrite_work().max(1),
            )
            .map_err(|_| Error::InvalidSource)?;
            let storage = litchi_iwa_text_wire::from_bytes(storage_payload, text_limits)
                .map_err(|_| Error::InvalidSource)?;
            self.budget.charge_retained(
                SidecarKind::RichTextPayloads,
                SidecarAllocation::Text,
                storage.len(),
            )?;
            let value = std::sync::Arc::<str>::from(storage.into_text());
            self.budget
                .decoded
                .text
                .try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1 })?;
            self.budget
                .decoded
                .text
                .insert(storage_identifier, std::sync::Arc::clone(&value));
            value
        };
        self.retain_text(SidecarKind::RichTextPayloads, 0, &value)
    }

    fn formula(
        &mut self,
        _key: u32,
        source: &[u8],
        row: u32,
        column: u32,
    ) -> Result<String, Self::Error> {
        let Some(resolver) = self.formula_names else {
            return Err(Error::UnsupportedDependency);
        };
        let rendered = sidecars::render_formula(
            source,
            1,
            row,
            column,
            self.rows,
            self.columns,
            resolver,
            &mut *self.budget,
        )?;
        if resolver.has_unresolved_reference() {
            return Err(Error::UnsupportedDependency);
        }
        Ok(rendered)
    }

    fn comment(&mut self, reference: SidecarReference) -> Result<Comment, Self::Error> {
        let storage = self.comment_storage(reference)?;
        let text = Box::<str>::from(storage.text());
        let timestamp = storage.creation_timestamp();
        let author_reference = storage.author_reference();
        let reply_references = storage.replies();
        let author = author_reference
            .map(|reference| self.read_author(reference))
            .transpose()?;
        if !reply_references.is_empty() {
            self.budget.budget.allocations(1).map_err(map_core_error)?;
            self.budget
                .budget
                .retained(
                    reply_references
                        .len()
                        .checked_mul(size_of::<CommentReply>())
                        .ok_or(Error::InvalidSource)?,
                )
                .map_err(map_core_error)?;
        }
        let mut replies = Vec::new();
        replies
            .try_reserve_exact(reply_references.len())
            .map_err(|_| Error::Allocation {
                amount: reply_references.len(),
            })?;
        for &reply in reply_references {
            replies.push(self.read_reply(reply)?);
        }
        Ok(Comment::from_owned_parts(
            text,
            timestamp,
            author,
            Some(replies.into_boxed_slice()),
        ))
    }

    fn retain_text(
        &mut self,
        _kind: SidecarKind,
        _key: u32,
        source: &str,
    ) -> Result<String, Self::Error> {
        self.budget.charge_text(source.len())?;
        let mut value = String::new();
        value
            .try_reserve_exact(source.len())
            .map_err(|_| Error::Allocation {
                amount: source.len(),
            })?;
        value.push_str(source);
        Ok(value)
    }

    fn missing(&mut self, _kind: SidecarKind, _key: u32) -> Self::Error {
        Error::InvalidSource
    }

    fn invalid_scalar(&mut self) -> Self::Error {
        Error::InvalidSource
    }
}

fn preflight_rich_text_payload(
    source: &[u8],
    limits: WireLimits,
) -> Result<(u64, litchi_iwa_common::wire::WirePreflight), Error> {
    let input = source.len().max(1);
    if input > limits.max_input_bytes() {
        return Err(limit_error(
            LimitKind::InputBytes,
            input,
            limits.max_input_bytes(),
        ));
    }
    let mut storage_identifier = None;
    let mut has_cell_owner = false;
    let report = preflight_wire_tree(source, limits, |visit| {
        let field = visit.field();
        match field.number() {
            1 => {
                if storage_identifier.is_some() || field.wire_type() != 2 {
                    return Err(litchi_iwa_common::Error::InvalidFormat(
                        "invalid rich-text storage reference".to_owned(),
                    ));
                }
                field.validate_canonical_framing()?;
                storage_identifier = Some(super::drawable_projection::local_reference(
                    field.payload(),
                    limits,
                )?);
            },
            3 => {
                if has_cell_owner || field.wire_type() != 2 {
                    return Err(litchi_iwa_common::Error::InvalidFormat(
                        "invalid rich-text cell owner".to_owned(),
                    ));
                }
                field.validate_canonical_framing()?;
                has_cell_owner = true;
            },
            _ => {},
        }
        Ok(WireDescent::Skip)
    })
    .map_err(|_| Error::InvalidSource)?;
    if !has_cell_owner {
        return Err(Error::InvalidSource);
    }
    Ok((storage_identifier.ok_or(Error::InvalidSource)?, report))
}

impl Package {
    /// Read one selected slide table into the archive-free common table model.
    ///
    /// The selected graph, model/DataStore, tile payloads, sidecar lists, and
    /// semantic values consume one aggregate budget.  All native objects,
    /// generated protobuf values, and object identifiers are discarded before
    /// this method returns.
    pub fn slide_table_cells<'slide>(
        &self,
        slide: impl Into<SlideSelector<'slide>>,
        table: impl Into<TableSelector>,
    ) -> Result<TableRead, Error> {
        let mut budget = ReadBudget::new(self)?;
        let selected = select_storage(
            self,
            slide.into(),
            table.into(),
            &mut budget.budget,
            core::SlideMetadata::Discovery,
        )
        .map_err(map_core_error)?;
        self.read_table(&selected, &mut budget, &mut None, None)
    }

    pub(super) fn display_table_cells<'a>(
        &'a self,
        model_identifier: u64,
        model_message_index: usize,
        payload: &'a [u8],
    ) -> Result<TableRead, Error> {
        let mut budget = ReadBudget::new(self)?;
        let wire = &mut budget.budget;
        let catalog = core::physical_catalog(self).map_err(map_core_error)?;
        wire.input(self.source_bytes().len())
            .map_err(map_core_error)?;
        wire.inventory(self, catalog).map_err(map_core_error)?;
        let (rows, columns) =
            core::validate_model_payload(payload, self, wire).map_err(map_core_error)?;
        core::validate_model_storage(
            self,
            &mut core::StorageChecks {
                messages: &budget.selected_messages,
                roles: &mut HashMap::new(),
            },
            model_identifier,
            model_message_index,
            payload,
            core::SlideMetadata::Discovery,
            wire,
        )
        .map_err(map_core_error)?;
        let selected = table_storage(self, payload, wire, false).map_err(map_core_error)?;
        if selected.model().number_of_rows() != rows
            || selected.model().number_of_columns() != columns
        {
            return Err(Error::InvalidSource);
        }
        self.read_table(&selected, &mut budget, &mut None, None)
    }

    fn read_table<'source>(
        &self,
        selected: &SelectedSlideTableStorage<'source>,
        budget: &mut ReadBudget<'source>,
        formula_names: &mut Option<FormulaNameResolver>,
        cache: Option<&mut wire_cells::TileCache<'source>>,
    ) -> Result<TableRead, Error> {
        let sidecars = read_sidecars(selected.data_store(), budget)?;
        if formula_names.is_none()
            && sidecars
                .list(SidecarKind::Formulas)
                .is_some_and(|list| !list.is_empty())
        {
            *formula_names = Some(FormulaNameResolver::build(self, budget)?);
        }
        let dimensions = Dimensions::new(
            selected.model().number_of_rows(),
            selected.model().number_of_columns(),
        );
        let table_name = budget.copy_owned_text(selected.model().table_name())?;
        let mut sink =
            KeynoteCellSink::new(table_name, dimensions, &sidecars, formula_names.as_ref());
        selected.read_into(
            |object_id, cell_budget| {
                cell_budget
                    .messages(object_id, wire_cells::TILE_MESSAGE_KIND)
                    .map(Some)
            },
            cache,
            budget,
            &mut sink,
        )?;
        sink.finish()
    }
}

/// Build the optional slide text in one catalog pass with a shared wire
/// budget. Retain only the rendered text, never a dense cell rectangle.
pub(super) fn presentation_tables(
    package: &Package,
    routes: &[(u64, u64, u64)],
    semantic: &mut super::SemanticBudget,
    render: fn(&Table, usize) -> Option<String>,
) -> super::ReadResult<HashMap<u64, String>> {
    if routes.is_empty() {
        return Ok(HashMap::new());
    }
    let mut budget = ReadBudget::new(package).map_err(projection_error)?;
    budget.budget.for_tables(routes.len());
    budget
        .budget
        .references(semantic.references)
        .map_err(map_core_error)
        .map_err(projection_error)?;
    let tables = render_tables(package, routes, &mut budget, render).map_err(projection_error)?;
    semantic.references = budget.budget.reference_count();
    Ok(tables)
}

fn render_tables<'a>(
    package: &'a Package,
    routes: &[(u64, u64, u64)],
    budget: &mut ReadBudget<'a>,
    render: fn(&Table, usize) -> Option<String>,
) -> Result<HashMap<u64, String>, Error> {
    // The drawable walk already read the model edge. Inspect the list
    // envelopes before decoding any table names, stores or tile routes.
    let mut models = Vec::new();
    models
        .try_reserve_exact(routes.len())
        .map_err(|_| Error::Allocation {
            amount: routes.len(),
        })?;
    let mut seen = std::collections::HashSet::new();
    seen.try_reserve(routes.len())
        .map_err(|_| Error::Allocation {
            amount: routes.len(),
        })?;
    for &(_, id, model) in routes {
        if !seen.insert(model) {
            return Err(Error::InvalidSource);
        }
        let object = package.object(model).ok_or(Error::InvalidSource)?;
        let (slot, message) = budget
            .selected_messages
            .select(model, &object.messages, &[6001])
            .map_err(|_| Error::Allocation { amount: 1 })?
            .unique()
            .map_err(|_| Error::UnsupportedDependency)?
            .ok_or(Error::InvalidSource)?;
        models.push((id, model, slot, message.data.as_slice()));
    }
    drop(seen);
    let mut eligible = sidecars::eligible_tables(
        models.iter().map(|t| t.3),
        |id| {
            // An empty store may encode its unused lists with the proto2
            // default ID. It has no segment edges. Populated tables still
            // resolve their required lists through the strict reader below.
            if id == 0 {
                return Ok(NativeMessages { messages: &[] });
            }
            budget.messages(id, table_data_list::TABLE_DATA_LIST_MESSAGE_KIND)
        },
        map_common_wire_error,
    )?;
    if !eligible.iter().any(|&include| include) {
        budget
            .budget
            .references(routes.len().saturating_mul(2))
            .map_err(map_core_error)?;
        return Ok(HashMap::new());
    }
    // Names outside the eligible set may still be referenced by formulas.
    let mut catalog = Vec::new();
    catalog
        .try_reserve_exact(routes.len())
        .map_err(|_| Error::Allocation {
            amount: routes.len(),
        })?;
    catalog.extend(routes.iter().map(|&(parent, id, _)| (parent, id)));
    let rooted =
        core::rooted_tables(package, &mut budget.budget, &catalog, true).map_err(map_core_error)?;
    let mut cache = wire_cells::TileCache::default();
    for (table, include) in models.iter().zip(&mut eligible) {
        if *include
            && core::empty_tiles(table.3, package, &mut budget.budget, &mut cache)
                .map_err(map_core_error)?
        {
            *include = false;
        }
    }
    let mut tables = HashMap::new();
    let count = eligible.iter().filter(|v| **v).count();
    if count == 0 {
        return Ok(tables);
    }
    tables
        .try_reserve(count)
        .map_err(|_| Error::Allocation { amount: count })?;
    let mut roles = HashMap::new();
    let mut names = Some(FormulaNameResolver::from_catalog(package, budget, rooted)?);
    let mut remaining = package.semantic_limits().max_text_bytes();
    let mut cells = 0usize;
    for ((id, model, slot, payload), include) in models.into_iter().zip(eligible) {
        if !include {
            continue;
        }
        let selected =
            table_storage(package, payload, &mut budget.budget, true).map_err(map_core_error)?;
        core::validate_storage_routes::<false>(
            package,
            &mut core::StorageChecks {
                messages: &budget.selected_messages,
                roles: &mut roles,
            },
            model,
            slot,
            selected.data_store(),
            core::SlideMetadata::Discovery,
            &mut budget.budget,
        )
        .map_err(map_core_error)?;
        budget.materialized_cells = 0;
        let read = package.read_table(&selected, budget, &mut names, Some(&mut cache))?;
        cells = cells.saturating_add(read.table().cell_count());
        check_materialized_cell_limit(cells)?;
        let text = render(read.table(), remaining).ok_or_else(|| {
            limit_error(
                LimitKind::OutputBytes,
                remaining.saturating_add(1),
                remaining,
            )
        })?;
        remaining -= text.len();
        tables.insert(id, text);
    }
    Ok(tables)
}

pub(super) fn projection_error(error: Error) -> super::ReadError {
    use super::{PayloadLimitKind, ReadError, SemanticPath};
    match error {
        Error::UnsupportedSource | Error::UnsupportedTopology | Error::UnsupportedDependency => {
            ReadError::UnsupportedTable
        },
        Error::Allocation { amount } => ReadError::Allocation {
            resource: "Keynote table text",
            amount,
        },
        Error::Limit {
            kind: LimitKind::References,
            observed,
            maximum,
        } => ReadError::SemanticLimit {
            kind: super::SemanticLimitKind::References,
            observed: usize::try_from(observed).unwrap_or(usize::MAX),
            maximum: usize::try_from(maximum).unwrap_or(usize::MAX),
            path: SemanticPath::Show,
        },
        Error::Limit {
            kind,
            observed,
            maximum,
        } => ReadError::PayloadLimit {
            kind: match kind {
                LimitKind::WireNesting => PayloadLimitKind::Nesting,
                LimitKind::WireFields | LimitKind::PayloadItems => PayloadLimitKind::Fields,
                LimitKind::WireWork => PayloadLimitKind::Work,
                _ => PayloadLimitKind::Bytes,
            },
            observed: usize::try_from(observed).unwrap_or(usize::MAX),
            maximum: usize::try_from(maximum).unwrap_or(usize::MAX),
            path: SemanticPath::Show,
        },
        _ => ReadError::InvalidFormat("invalid Keynote table or reference".into()),
    }
}

fn limit_error(kind: LimitKind, observed: usize, maximum: usize) -> Error {
    Error::Limit {
        kind,
        observed: usize_as_u64(observed),
        maximum: usize_as_u64(maximum),
    }
}

fn usize_as_u64(value: usize) -> u64 {
    u64::try_from(value).unwrap_or(u64::MAX)
}

fn map_core_error(error: core::Error) -> Error {
    match error {
        core::Error::UnsupportedSource => Error::UnsupportedSource,
        core::Error::UnsupportedDependency => Error::UnsupportedDependency,
        core::Error::UnsupportedTopology => Error::UnsupportedTopology,
        core::Error::AmbiguousSelector => Error::AmbiguousSelector,
        core::Error::EmptySlideName => Error::EmptySlideName,
        core::Error::SlideNameNotFound => Error::SlideNameNotFound,
        core::Error::SlidePositionNotFound(position) => Error::SlidePositionNotFound { position },
        core::Error::TablePositionNotFound(position) => Error::TablePositionNotFound { position },
        core::Error::Limit {
            kind,
            observed,
            maximum,
        } => Error::Limit {
            kind: map_core_limit(kind),
            observed,
            maximum,
        },
        core::Error::Allocation(amount) => Error::Allocation { amount },
        core::Error::InvalidSource
        | core::Error::Read
        | core::Error::Wire
        | core::Error::Codec
        | core::Error::Archive
        | core::Error::Verification => Error::InvalidSource,
    }
}

fn map_core_limit(kind: core::LimitKind) -> LimitKind {
    match kind {
        core::LimitKind::InputBytes => LimitKind::InputBytes,
        core::LimitKind::OutputBytes => LimitKind::OutputBytes,
        core::LimitKind::Entries => LimitKind::Entries,
        core::LimitKind::EntryBytes => LimitKind::EntryBytes,
        core::LimitKind::TotalBytes => LimitKind::TotalBytes,
        core::LimitKind::PayloadObjects => LimitKind::PayloadObjects,
        core::LimitKind::PayloadMessages => LimitKind::PayloadMessages,
        core::LimitKind::References => LimitKind::References,
        core::LimitKind::WireFields => LimitKind::WireFields,
        core::LimitKind::WireNesting => LimitKind::WireNesting,
        core::LimitKind::WireWork => LimitKind::WireWork,
        core::LimitKind::Allocations => LimitKind::Allocations,
        core::LimitKind::Retained => LimitKind::Retained,
        core::LimitKind::Scratch => LimitKind::Scratch,
        core::LimitKind::Components => LimitKind::Components,
    }
}

fn map_table_cell_issue(issue: wire_cells::TableCellIssue) -> Error {
    match issue {
        wire_cells::TableCellIssue::Allocation { amount, .. } => Error::Allocation { amount },
        wire_cells::TableCellIssue::StorageDecode(error) => map_storage_error(error),
        wire_cells::TableCellIssue::CellValueDecode { error, .. } => map_cell_value_error(error),
        wire_cells::TableCellIssue::RawLimitExceeded {
            kind,
            observed,
            maximum,
        } => limit_error(map_raw_limit_kind(kind), observed, maximum),
        wire_cells::TableCellIssue::CounterOverflow
        | wire_cells::TableCellIssue::MissingTile { .. }
        | wire_cells::TableCellIssue::MissingTilePayload { .. }
        | wire_cells::TableCellIssue::DuplicateTilePayload { .. }
        | wire_cells::TableCellIssue::TileIndexOutOfBounds { .. }
        | wire_cells::TableCellIssue::TileRowOutOfBounds { .. }
        | wire_cells::TableCellIssue::RowCoordinateOverflow { .. }
        | wire_cells::TableCellIssue::TableRowOutOfBounds { .. }
        | wire_cells::TableCellIssue::DuplicateTileRow { .. }
        | wire_cells::TableCellIssue::CellStorageOutOfBounds { .. } => Error::InvalidSource,
    }
}

const fn map_raw_limit_kind(kind: litchi_numbers_wire::LimitKind) -> LimitKind {
    match kind {
        litchi_numbers_wire::LimitKind::InputBytes | litchi_numbers_wire::LimitKind::TailBytes => {
            LimitKind::InputBytes
        },
        litchi_numbers_wire::LimitKind::OutputBytes => LimitKind::OutputBytes,
        litchi_numbers_wire::LimitKind::Fields => LimitKind::WireFields,
        litchi_numbers_wire::LimitKind::Items => LimitKind::PayloadItems,
        _ => LimitKind::InputBytes,
    }
}

fn map_storage_error(error: storage::DecodeError) -> Error {
    let Some(limit) = error.resource_limit() else {
        return Error::InvalidSource;
    };
    match limit {
        storage::DecodeLimit::Bytes { observed, maximum }
        | storage::DecodeLimit::Retained { observed, maximum } => {
            limit_error(LimitKind::InputBytes, observed, maximum)
        },
        storage::DecodeLimit::References { observed, maximum } => {
            limit_error(LimitKind::References, observed, maximum)
        },
        storage::DecodeLimit::Text { observed, maximum } => {
            limit_error(LimitKind::Retained, observed, maximum)
        },
        storage::DecodeLimit::Fields { observed, maximum } => {
            limit_error(LimitKind::WireFields, observed, maximum)
        },
        storage::DecodeLimit::Work { observed, maximum } => {
            limit_error(LimitKind::WireWork, observed, maximum)
        },
        storage::DecodeLimit::Nesting { observed, maximum } => {
            limit_error(LimitKind::WireNesting, observed as usize, maximum as usize)
        },
        storage::DecodeLimit::Allocation { requested } => Error::Allocation { amount: requested },
        _ => Error::InvalidSource,
    }
}

fn map_cell_value_error(_error: litchi_numbers_wire::cell_value::DecodeError) -> Error {
    Error::InvalidSource
}

fn map_common_wire_error(error: litchi_iwa_common::Error) -> Error {
    match error {
        litchi_iwa_common::Error::LimitExceeded {
            kind,
            observed,
            limit,
        } => limit_error(
            match kind {
                litchi_iwa_common::LimitKind::InputBytes => LimitKind::InputBytes,
                litchi_iwa_common::LimitKind::Fields => LimitKind::WireFields,
                litchi_iwa_common::LimitKind::OutputBytes => LimitKind::OutputBytes,
                litchi_iwa_common::LimitKind::Nesting => LimitKind::WireNesting,
                litchi_iwa_common::LimitKind::RewriteWork => LimitKind::WireWork,
                litchi_iwa_common::LimitKind::TableRows
                | litchi_iwa_common::LimitKind::TableColumns
                | litchi_iwa_common::LimitKind::TableCells
                | litchi_iwa_common::LimitKind::MaterializedCells => LimitKind::PayloadItems,
            },
            observed,
            limit,
        ),
        litchi_iwa_common::Error::Allocation { amount, .. } => Error::Allocation { amount },
        _ => Error::InvalidSource,
    }
}

fn map_sidecar_issue(issue: SidecarIssue) -> Error {
    match issue {
        SidecarIssue::StorageDecode { error, .. } => map_storage_error(error),
        SidecarIssue::CommentDecode(error) => map_comment_decode_error(error),
        SidecarIssue::FormulaDecode(error) => map_formula_decode_error(error),
        SidecarIssue::Coordinator(issue) => map_coordinator_issue(issue),
        SidecarIssue::Allocation { amount, .. } => Error::Allocation { amount },
        SidecarIssue::InvalidEntry { .. }
        | SidecarIssue::ZeroReference { .. }
        | SidecarIssue::MissingPayload { .. }
        | SidecarIssue::DuplicatePayload { .. }
        | SidecarIssue::DuplicateKey { .. }
        | SidecarIssue::DuplicateSegmentReference { .. }
        | SidecarIssue::DuplicateList { .. }
        | SidecarIssue::ZeroUuid
        | SidecarIssue::InvalidReplies => Error::InvalidSource,
    }
}

fn map_coordinator_issue(issue: table_data_list::CoordinatorIssue) -> Error {
    use table_data_list::CoordinatorIssue;
    match issue {
        CoordinatorIssue::EntryLimit { observed, maximum } => Error::Limit {
            kind: LimitKind::PayloadItems,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        CoordinatorIssue::Allocation { amount, .. } => Error::Allocation { amount },
        CoordinatorIssue::MissingRoot { .. }
        | CoordinatorIssue::DuplicateRoot { .. }
        | CoordinatorIssue::MissingSegment { .. }
        | CoordinatorIssue::MissingSegmentPayload { .. }
        | CoordinatorIssue::DuplicateSegmentPayload { .. }
        | CoordinatorIssue::WrongSegmentType { .. }
        | CoordinatorIssue::KeyRangeOverflow { .. }
        | CoordinatorIssue::MissingKeyRange { .. }
        | CoordinatorIssue::EntryOutsideKeyRange { .. }
        | CoordinatorIssue::DuplicateEntryKey { .. } => Error::InvalidSource,
    }
}

fn map_comment_decode_error(error: comment_storage_codec::DecodeError) -> Error {
    use comment_storage_codec::DecodeLimit;
    match error.resource_limit() {
        Some(DecodeLimit::Bytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::InputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::OutputBytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::OutputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::References { observed, maximum })
        | Some(DecodeLimit::Replies { observed, maximum })
        | Some(DecodeLimit::ReferenceBytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::References,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Text { observed, maximum }) => Error::Limit {
            kind: LimitKind::PayloadItems,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Fields { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireFields,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Work { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Nesting { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireNesting,
            observed: u64::from(observed),
            maximum: u64::from(maximum),
        },
        Some(DecodeLimit::Allocations { observed, maximum })
        | Some(DecodeLimit::Scratch { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Retained { observed, maximum }) => Error::Limit {
            kind: LimitKind::Retained,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(_) | None => Error::InvalidSource,
    }
}

fn map_formula_decode_error(error: numbers_formula_codec::DecodeError) -> Error {
    use numbers_formula_codec::DecodeLimit;
    match error.resource_limit() {
        Some(DecodeLimit::Bytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::InputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Fields { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireFields,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Work { observed, maximum })
        | Some(DecodeLimit::Nodes { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Owners { observed, maximum }) => Error::Limit {
            // The Pages compatibility reader exposes resolved owner entries
            // through its existing payload-reference dimension.
            kind: LimitKind::References,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Nesting { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireNesting,
            observed: u64::from(observed),
            maximum: u64::from(maximum),
        },
        Some(DecodeLimit::Text { observed, maximum }) => Error::Limit {
            kind: LimitKind::OutputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Allocation { requested }) => Error::Allocation { amount: requested },
        None => Error::InvalidSource,
    }
}

fn map_author_decode_error(error: annotation_author_codec::DecodeError) -> Error {
    use annotation_author_codec::DecodeLimit;
    match error.resource_limit() {
        Some(DecodeLimit::Bytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::InputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::OutputBytes { observed, maximum }) => Error::Limit {
            kind: LimitKind::OutputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Fields { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireFields,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Work { observed, maximum })
        | Some(DecodeLimit::Allocations { observed, maximum })
        | Some(DecodeLimit::Scratch { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Nesting { observed, maximum }) => Error::Limit {
            kind: LimitKind::WireNesting,
            observed: u64::from(observed),
            maximum: u64::from(maximum),
        },
        Some(DecodeLimit::References { observed, maximum }) => Error::Limit {
            kind: LimitKind::References,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Text { observed, maximum }) => Error::Limit {
            kind: LimitKind::PayloadItems,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(DecodeLimit::Retained { observed, maximum }) => Error::Limit {
            kind: LimitKind::Retained,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
        },
        Some(_) | None => Error::InvalidSource,
    }
}

fn map_common_table_error(error: litchi_iwa_common::table::model::Error) -> Error {
    match error {
        litchi_iwa_common::table::model::Error::Allocation { amount, .. } => {
            Error::Allocation { amount }
        },
        litchi_iwa_common::table::model::Error::BudgetExceeded { requested, maximum } => {
            limit_error(LimitKind::PayloadItems, requested, maximum)
        },
        _ => Error::InvalidSource,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_iwa_common::table::cell::value::Value;

    #[test]
    fn projection_preserves_unsupported_corrupt_and_limit_categories() {
        use crate::ReadError;
        assert!(matches!(
            projection_error(Error::UnsupportedSource),
            ReadError::UnsupportedTable
        ));
        assert!(matches!(
            projection_error(Error::InvalidSource),
            ReadError::InvalidFormat(_)
        ));
        assert!(matches!(
            projection_error(limit_error(LimitKind::References, 9, 8)),
            ReadError::SemanticLimit {
                kind: crate::SemanticLimitKind::References,
                observed: 9,
                maximum: 8,
                ..
            }
        ));
    }

    #[test]
    fn native_slide_table_read_resolves_values_comments_and_empty_replies() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let read = package
            .slide_table_cells(0, 0)
            .expect("focused Keynote table read");

        assert_eq!(read.dimensions(), Dimensions::new(5, 4));
        assert_eq!(
            read.get_a1("A1").unwrap(),
            Some(&Value::Text("Buffa discovery\n".into()))
        );
        assert_eq!(
            read.get_a1("A2").unwrap(),
            Some(&Value::Text("Café 北京".into()))
        );
        let number = Value::number(12.5).unwrap();
        assert_eq!(read.get_a1("B2").unwrap(), Some(&number));
        assert_eq!(read.get_a1("C2").unwrap(), Some(&Value::Boolean(true)));
        assert_eq!(
            read.get_a1("D2").unwrap(),
            Some(&Value::Formula("=(B2+1)".into()))
        );

        assert_eq!(
            read.table().formula_cache(At::new(1, 3)),
            Some(&litchi_iwa_common::formula::FormulaCachedValue::number(13.5).unwrap())
        );

        assert!(
            package
                .text()
                .unwrap()
                .contains("Café 北京\t12.5\tTRUE\t13.5")
        );
        let comment = read.get_comment_a1("D2").unwrap().expect("formula comment");
        assert_eq!(comment.text(), "Focused Keynote table read — Café 北京");
        assert_eq!(
            comment.author().and_then(CommentAuthor::display_name),
            Some("Ryker Zhu")
        );
        assert!(comment.timestamp().is_some());
        assert_eq!(comment.replies(), Some([].as_slice()));
    }

    #[test]
    fn formula_names_read_when_work_budget_exceeds_input_ceiling() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let limits = crate::SourceLimits::builder()
            .max_input_bytes(1024 * 1024)
            .and_then(|limits| limits.max_aggregate_bytes(8 * 1024 * 1024))
            .and_then(|limits| limits.build())
            .expect("finite source limits");
        let package = Package::from_bytes_with_options(
            source,
            crate::OpenOptions::new().source_limits(limits),
        )
        .expect("native Keynote table fixture");
        let budget = ReadBudget::new(&package).expect("focused read budget");
        let ceiling = budget.limits().expect("read limits").max_input_bytes();
        let wire = formula_name_wire_limits(&budget, 16).expect("formula-name wire limits");
        assert!(wire.max_input_bytes() <= ceiling);
        assert!(matches!(
            formula_name_wire_limits(&budget, ceiling + 1),
            Err(Error::Limit {
                kind: LimitKind::InputBytes,
                ..
            })
        ));
        package
            .validate()
            .expect("table text reads within the limits");
    }

    #[test]
    fn materialized_cell_ceiling_is_inclusive_and_cumulative() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let mut budget = ReadBudget::new(&package).expect("focused read budget");
        let first = MAX_MATERIALIZED_CELLS - 257;
        let second = 257;
        let total = first.checked_add(second).expect("test count fits usize");
        assert_eq!(total, MAX_MATERIALIZED_CELLS);
        TableCellReadBudget::check_materialized_cells(&mut budget, first)
            .expect("first bounded batch");
        TableCellReadBudget::check_materialized_cells(&mut budget, total)
            .expect("legacy ceiling is inclusive");
        assert_eq!(budget.materialized_cells, MAX_MATERIALIZED_CELLS);

        let error = TableCellReadBudget::check_materialized_cells(&mut budget, total + 1)
            .expect_err("the next cumulative cell must be refused");
        assert_eq!(
            error,
            Error::Limit {
                kind: LimitKind::PayloadItems,
                observed: usize_as_u64(MAX_MATERIALIZED_CELLS + 1),
                maximum: usize_as_u64(MAX_MATERIALIZED_CELLS),
            }
        );
    }

    #[test]
    fn unknown_formula_owner_is_refused_instead_of_getting_a_synthetic_prefix() {
        let resolver = FormulaNameResolver {
            table_names: vec!["Table 1".into()],
            owners: HashMap::new(),
            categories: HashMap::new(),
            unresolved_table: FlagCell::new(false),
            unresolved_category: FlagCell::new(false),
        };
        let owner = numbers_formula_codec::FormulaRenderCfuuid {
            has_uuid_bytes: false,
            word0: Some(1),
            word1: Some(2),
            word2: Some(3),
            word3: Some(4),
        };
        assert!(resolver.table_prefix(&owner).is_none());
        assert!(resolver.has_unresolved_reference());
    }

    #[test]
    fn rooted_formula_names_render_table_only_and_known_categories() {
        let resolver = FormulaNameResolver {
            table_names: vec!["Table 1".into()],
            owners: HashMap::from([([1, 2, 3, 4], 0)]),
            categories: HashMap::from([([9, 8], "Region".into())]),
            unresolved_table: FlagCell::new(false),
            unresolved_category: FlagCell::new(false),
        };
        let owner = numbers_formula_codec::FormulaRenderCfuuid {
            has_uuid_bytes: true,
            word0: Some(1),
            word1: Some(2),
            word2: Some(3),
            word3: Some(4),
        };
        assert_eq!(resolver.table_only_name(&owner), Some("Table 1"));
        assert_eq!(
            resolver.category_name(FormulaCategoryId { lower: 9, upper: 8 }),
            Some("Region")
        );
        assert_eq!(
            resolver.category_name(FormulaCategoryId { lower: 1, upper: 0 }),
            Some("Grand Total")
        );
        assert!(!resolver.has_unresolved_reference());
    }

    #[test]
    fn rooted_native_table_catalog_proves_table_info_name() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let mut budget = ReadBudget::new(&package).expect("focused read budget");
        let names = core::rooted_table_name_catalog(&package, &mut budget.budget)
            .expect("rooted table catalog");
        assert_eq!(names.len(), 1);
        assert_eq!(names[0].name.as_ref(), "Table 1");
        assert_ne!(names[0].table_info_identifier, 0);
    }

    #[test]
    fn presentation_checks_the_same_storage_edges_without_retaining_edit_routes() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let mut budget = ReadBudget::new(&package).expect("read budget");
        let names = core::rooted_table_name_catalog(&package, &mut budget.budget).unwrap();
        let (model, slot) = names[0].model;
        let payload = &package.object(model).unwrap().messages[slot].data;
        let selected = table_storage(&package, payload, &mut budget.budget, true).unwrap();
        let mut roles = HashMap::new();
        let mut checks = core::StorageChecks {
            messages: &budget.selected_messages,
            roles: &mut roles,
        };
        let routes = core::validate_storage_routes::<true>(
            &package,
            &mut checks,
            model,
            slot,
            selected.data_store(),
            core::SlideMetadata::Discovery,
            &mut budget.budget,
        )
        .unwrap();
        assert!(!routes.is_empty());
        let expected = checks.roles.clone();
        checks.roles.clear();
        for _ in 0..2 {
            let routes = core::validate_storage_routes::<false>(
                &package,
                &mut checks,
                model,
                slot,
                selected.data_store(),
                core::SlideMetadata::Discovery,
                &mut budget.budget,
            )
            .unwrap();
            assert!(routes.is_empty());
            assert_eq!(*checks.roles, expected);
        }
    }

    #[test]
    fn rich_text_accepts_local_storage_with_optional_fields() {
        let source = [10, 6, 8, 7, 24, 0, 32, 1, 26, 1, 0];
        let (id, _) = preflight_rich_text_payload(&source, WireLimits::default()).unwrap();
        assert_eq!(id, 7);
    }

    #[test]
    fn rich_text_reference_preflight_rejects_duplicate_storage_fields() {
        let source = [
            0x0a, 0x02, 0x08, 0x07, // field 1: storage ref
            0x0a, 0x02, 0x08, 0x08, // duplicate field 1
            0x1a, 0x01, 0x00, // field 3: cell owner marker
        ];
        assert!(matches!(
            preflight_rich_text_payload(&source, WireLimits::default()),
            Err(Error::InvalidSource)
        ));
    }

    #[test]
    fn rich_text_storage_rejects_cross_kind_duplicates_in_either_order() {
        for messages in [
            [
                RawMessage {
                    type_: RICH_TEXT_STORAGE_MESSAGE_KINDS[0],
                    data: vec![1],
                },
                RawMessage {
                    type_: RICH_TEXT_STORAGE_MESSAGE_KINDS[1],
                    data: vec![2],
                },
            ],
            [
                RawMessage {
                    type_: RICH_TEXT_STORAGE_MESSAGE_KINDS[1],
                    data: vec![1],
                },
                RawMessage {
                    type_: RICH_TEXT_STORAGE_MESSAGE_KINDS[0],
                    data: vec![2],
                },
            ],
        ] {
            assert!(matches!(
                KeynoteCellSidecarResolver::canonical_message_kinds(
                    NativeMessages {
                        messages: &messages
                    },
                    &RICH_TEXT_STORAGE_MESSAGE_KINDS,
                ),
                Err(Error::InvalidSource)
            ));
        }
    }

    #[test]
    fn formula_envelope_budget_covers_recursive_wire_scan() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let mut budget = ReadBudget::new(&package).expect("focused read budget");
        let selected = selected_slide_table_storage(
            &package,
            SlideSelector::position(Position::new(0)),
            TableSelector::position(Position::new(0)),
            &mut budget.budget,
        )
        .expect("selected native table");
        let formulas = read_one_sidecar(
            SidecarKind::Formulas,
            selected.data_store().formula_table().identifier(),
            &mut budget,
        )
        .expect("native formula sidecar");
        let formula = formulas
            .iter()
            .find_map(|(_key, value)| value.formula())
            .expect("native formula source");
        let limits = budget
            .formula_envelope_limits(formula)
            .expect("residual formula limits");
        assert!(limits.max_input_bytes > formula.len());
        let report = formula_envelope::preflight_formula_envelope(formula, limits)
            .expect("recursive formula envelope");
        assert!(report.scanned_bytes() > formula.len());
    }

    #[test]
    fn formula_render_budget_accepts_exact_residual_output() {
        let source =
            include_bytes!("../../../../test-data/iwork/keynote/slide-table-read-native.key");
        let package = Package::from_bytes(source).expect("native Keynote table fixture");
        let mut budget = ReadBudget::new(&package).expect("focused read budget");
        FormulaRenderBudget::charge(&mut budget, 1).expect("initial output byte");
        let remaining = budget
            .budget
            .remaining_output()
            .expect("remaining output budget");
        FormulaRenderBudget::check(&budget, remaining)
            .expect("exact residual output is still admissible");
        FormulaRenderBudget::charge(&mut budget, remaining).expect("exact residual output charge");
        assert_eq!(budget.output_bytes, remaining.saturating_add(1));
        assert!(budget.budget.remaining_output().is_err());
    }
}

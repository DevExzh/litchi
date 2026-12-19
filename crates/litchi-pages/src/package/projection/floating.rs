//! Page-owned drawings are siblings of the text story. The document's
//! stacking list also mentions the body and can repeat these objects.
use std::{collections::HashSet, num::NonZeroU64};

use litchi_iwa_common::wire::WireFieldView;

use super::super::{
    body_table_merges as merge, body_table_title as title, table_cells, table_lock,
};
use super::{
    Package, PackageError, PackageResult, RetainedTextBudget, graph, graph_error, invalid,
};
use crate::{Position, drawable::PageDrawable};
use litchi_iwa_core::RawMessage;

#[derive(Debug, Default)]
pub(in crate::package) struct Floating {
    pub(super) items: Box<[(Position, PageDrawable)]>,
    pub(super) retained_bytes: usize,
}

impl Package {
    /// Text-bearing objects positioned on pages, in ascending zero-based
    /// page order and then stored order. These do not consume body markers.
    /// Page content is independent of [Self::body_is_enabled].
    ///
    /// # Errors
    ///
    /// Invalid drawing references and exceeded text or graph limits prevent
    /// delivery of a partial list. A shape whose text storage cannot be
    /// read is skipped, and a storage shared by linked frames is read once,
    /// under the first frame.
    pub fn page_drawables(&self) -> PackageResult<&[(Position, PageDrawable)]> {
        Ok(&self.floating()?.items)
    }

    pub(super) fn floating(&self) -> PackageResult<&Floating> {
        if let Some(value) = self.state.floating.get() {
            return Ok(value);
        }
        let value = self.read_floating()?;
        Ok(self.state.floating.get_or_init(|| value))
    }

    fn read_floating(&self) -> PackageResult<Floating> {
        let mut budget = graph::Budget::new(self).map_err(graph_error)?;
        let components = self.state.source.components();
        let document = components
            .get(graph::DOCUMENT_COMPONENT)
            .ok_or_else(invalid)?;
        let archive = document.archive();
        let root = archive
            .object(graph::ROOT_OBJECT_IDENTIFIER)
            .ok_or_else(invalid)?;
        let (_, root) = graph::unique_message(root, 10_000).map_err(graph_error)?;
        let root = budget.parse(&root.data, 1).map_err(graph_error)?;
        let Some(reference) = graph::unique_field(&root, 3, 2).map_err(graph_error)? else {
            return Ok(Floating::default());
        };
        let id = graph::parse_reference(reference.payload(), &mut budget).map_err(graph_error)?;
        // Empty page lists are common. Avoid building a document-wide object
        // index just to determine that the body is the only source of text.
        let group = archive
            .object(id.get())
            .or_else(|| {
                components
                    .iter()
                    .find_map(|part| part.archive().object(id.get()))
            })
            .ok_or_else(invalid)?;
        let (slot, message) = graph::unique_message(group, 10_010).map_err(graph_error)?;
        graph::validate_message_metadata(group, slot).map_err(graph_error)?;
        if message.data.is_empty() {
            return Ok(Floating::default());
        }
        let body = graph::unique_field(&root, 4, 2)
            .map_err(graph_error)?
            .map(|field| graph::parse_reference(field.payload(), &mut budget))
            .transpose()
            .map_err(graph_error)?;
        let references = page_references(&message.data, &mut budget).map_err(graph_error)?;
        if references.is_empty() {
            return Ok(Floating::default());
        }
        let index = graph::ObjectIndex::new(self, &mut budget).map_err(graph_error)?;
        let maximum = super::super::effective_text_limit(self.state.source.limits())
            .min(self.state.semantic_limits.max_text_bytes());
        let mut retained = RetainedTextBudget::new(maximum);
        let mut items = Vec::new();
        let mut storage_ids = HashSet::new();
        let mut tables = Vec::new();
        let mut models = HashSet::new();
        for (ordinal, &(_, drawable)) in references.iter().enumerate() {
            let object = index.get(drawable).map_err(graph_error)?.object;
            if let Some((slot, info)) = index
                .selected(object, &[6000, 6003])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
            {
                graph::validate_message_metadata(object, slot).map_err(graph_error)?;
                let model = budget.table_model(&info.data).map_err(graph_error)?;
                models
                    .try_reserve(1)
                    .map_err(|_| PackageError::Allocation { amount: 1 })?;
                if !models.insert(model) {
                    return Err(invalid());
                }
                let owner = index.get(model).map_err(graph_error)?.object;
                let (slot, message) = index
                    .selected(owner, &[6000, 6001])
                    .map_err(graph_error)?
                    .unique()
                    .map_err(|_| invalid())?
                    .ok_or_else(invalid)?;
                graph::validate_message_metadata(owner, slot).map_err(graph_error)?;
                tables
                    .try_reserve(1)
                    .map_err(|_| PackageError::Allocation { amount: 1 })?;
                tables.push((ordinal, drawable, message));
                continue;
            }
            let Some((slot, shape)) = index
                .selected(object, &[graph::SHAPE_INFO_MESSAGE_TYPE])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
            else {
                continue;
            };
            graph::validate_message_metadata(object, slot).map_err(graph_error)?;
            let Some(storage) =
                graph::readable_shape_storage(&shape.data, &mut budget).map_err(graph_error)?
            else {
                continue;
            };
            // A storage that is the body or the drawable itself holds no
            // shape text. Linked frames share one storage, so its text
            // belongs to the first frame only.
            if Some(storage.identifier) == body || storage.identifier == drawable {
                continue;
            }
            storage_ids
                .try_reserve(1)
                .map_err(|_| PackageError::Allocation { amount: 1 })?;
            if !storage_ids.insert(storage.identifier) {
                continue;
            }
            // A missing or malformed storage object skips this shape only.
            // Resource limits still stop the read.
            let text = match self.read_shape_text(
                storage.identifier,
                &index,
                &mut budget,
                &mut retained,
            ) {
                Ok(text) => text,
                Err(PackageError::InvalidFormat(_)) => continue,
                Err(error) => return Err(error),
            };
            if !text.is_empty() {
                let item = if storage.text_box {
                    PageDrawable::TextBox(text)
                } else {
                    PageDrawable::Shape(text)
                };
                items
                    .try_reserve(1)
                    .map_err(|_| PackageError::Allocation { amount: 1 })?;
                items.push((ordinal, item));
            }
        }
        if !tables.is_empty() {
            let selected =
                super::eligible_tables(&index, tables.iter().map(|(_, _, m)| m.data.as_slice()))?;
            drop(index);
            items
                .try_reserve(tables.len())
                .map_err(|_| PackageError::Allocation {
                    amount: tables.len(),
                })?;
            self.read_page_tables(&tables, selected, &mut retained, &mut items)?;
            items.sort_unstable_by_key(|(ordinal, _)| *ordinal);
        }
        let mut drawings = Vec::new();
        drawings
            .try_reserve_exact(items.len())
            .map_err(|_| PackageError::Allocation {
                amount: items.len(),
            })?;
        for (ordinal, item) in items {
            drawings.push((references[ordinal].0, item));
        }
        Ok(Floating {
            items: drawings.into_boxed_slice(),
            retained_bytes: retained.retained_bytes,
        })
    }

    fn read_page_tables(
        &self,
        tables: &[(usize, NonZeroU64, &RawMessage)],
        selected: Vec<bool>,
        retained: &mut RetainedTextBudget,
        items: &mut Vec<(usize, PageDrawable)>,
    ) -> PackageResult<()> {
        let mut wire = table_lock::WireBudget::new(self.state.source.limits())
            .map_err(table_cells::map_lock_error)?;
        wire.for_tables(tables.len());
        wire.charge_source_catalog(&self.state.source)
            .map_err(table_cells::map_lock_error)?;
        let mut targets = Vec::new();
        targets
            .try_reserve_exact(tables.len())
            .map_err(|_| PackageError::Allocation {
                amount: tables.len(),
            })?;
        for (&(position, drawable_identifier, message), eligible) in tables.iter().zip(selected) {
            if !eligible {
                continue;
            }
            let (table_name, table_rows, table_columns) =
                table_lock::decode_table_model_facts(&mut wire, &message.data)
                    .map_err(table_cells::map_lock_error)?;
            targets.push(table_lock::ProjectionModel {
                position,
                drawable_identifier,
                message,
                table_name,
                table_rows,
                table_columns,
            });
        }
        table_cells::project_tables(self, wire, &targets, |target, cells, budget| {
            retained.charge_table(&cells)?;
            let merges = merge::read_model_regions(
                target.message,
                target.table_rows,
                target.table_columns,
                budget,
            )
            .map_err(|error| match error {
                merge::Error::Allocation { amount } => PackageError::Allocation { amount },
                merge::Error::Limit {
                    observed, maximum, ..
                } => table_limit(observed, maximum),
                _ => invalid(),
            })?;
            let title =
                title::model_settings(target.message, budget).map_err(|error| match error {
                    title::Error::Allocation { amount } => PackageError::Allocation { amount },
                    title::Error::Limit {
                        observed, maximum, ..
                    } => table_limit(observed, maximum),
                    _ => invalid(),
                })?;
            items.push((
                target.position,
                PageDrawable::Table {
                    cells,
                    merges,
                    title,
                },
            ));
            Ok(())
        })
    }
}

fn table_limit(observed: u64, maximum: u64) -> PackageError {
    PackageError::PayloadLimit {
        observed: usize::try_from(observed).unwrap_or(usize::MAX),
        limit: usize::try_from(maximum).unwrap_or(usize::MAX),
    }
}

fn nested(field: WireFieldView<'_>) -> graph::GraphResult<&[u8]> {
    if field.wire_type() != 2 {
        return Err(graph::GraphError::InvalidSource);
    }
    field
        .validate_canonical_framing()
        .map_err(graph::map_wire_error)?;
    Ok(field.payload())
}

fn page_references(
    data: &[u8],
    budget: &mut graph::Budget,
) -> graph::GraphResult<Vec<(Position, NonZeroU64)>> {
    use graph::GraphError;
    let groups = budget.parse(data, 1)?;
    let mut entries = Vec::new();
    let mut seen = HashSet::new();
    for group in groups.fields().filter(|f| f.number() == 1) {
        let page = budget.parse(nested(group)?, 2)?;
        let number = graph::unique_field(&page, 1, 0)?.ok_or(GraphError::InvalidSource)?;
        let number = u32::try_from(graph::canonical_varint(number.payload())?)
            .map_err(|_| GraphError::InvalidSource)?;
        let position = Position::new(number as usize);
        // Modern saves use the combined list. Older layouts can carry
        // separate background and foreground entries for the same page.
        let combined = page.fields().any(|f| f.number() == 4);
        let lists = if combined { 4..=4 } else { 2..=3 };
        for list in lists {
            for field in page.fields().filter(|f| f.number() == list) {
                let entry = budget.parse(nested(field)?, 3)?;
                let Some(reference) = graph::unique_field(&entry, 1, 2)? else {
                    continue;
                };
                let drawable = graph::parse_reference(reference.payload(), budget)?;
                seen.try_reserve(1)
                    .map_err(|_| GraphError::Allocation { amount: 1 })?;
                if !seen.insert(drawable) {
                    return Err(GraphError::InvalidSource);
                }
                entries
                    .try_reserve(1)
                    .map_err(|_| GraphError::Allocation { amount: 1 })?;
                entries.push((position, drawable));
            }
        }
    }
    entries.sort_by_key(|(page, _)| page.get());
    Ok(entries)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn page_lists_use_combined_entries_or_the_two_legacy_layers() -> PackageResult<()> {
        let package = Package::from_bytes(include_bytes!(
            "../../../../../test-data/iwork/pages/floating-text.pages"
        ))?;
        let read = |bytes: &[u8]| {
            let mut budget = graph::Budget::new(&package)?;
            page_references(bytes, &mut budget)
        };
        // Page 2 supplies both a compatibility entry and a combined list.
        // Page 0 stores the foreground first on the wire.
        let modern = [10, 14, 8, 2, 18, 4, 10, 2, 8, 7, 34, 4, 10, 2, 8, 9];
        let legacy = [10, 14, 8, 0, 26, 4, 10, 2, 8, 6, 18, 4, 10, 2, 8, 5];
        let entries = read(&[modern, legacy].concat()).map_err(graph_error)?;
        let positions: Vec<_> = entries.iter().map(|(p, id)| (p.get(), id.get())).collect();
        assert_eq!(positions, [(0, 5), (0, 6), (2, 9)]);
        assert!(read(&[modern, modern].concat()).is_err());
        assert!(read(&[10, 0]).is_err());
        assert!(read(&[10, 4, 8, 0, 8, 1]).is_err());
        assert!(read(&[10, 4, 8, 0, 32, 0]).is_err());
        assert!(read(&[10, 8, 8, 0, 34, 4, 10, 2, 8, 0]).is_err());
        Ok(())
    }
}

//! Stage literal edits on text storages owned by shapes, including nested groups.

use super::super::{
    SemanticBudget,
    drawable_projection::{Drawables, GroupText},
    slide_table_cells,
};
use super::{
    DrawableSelector, Edit, Error, Kind, Operation, Refusal, SlideSelector, Unsupported, inventory,
    lift, map_read_error, read_limits,
};
use std::ops::Range;

#[derive(Clone)]
pub(super) struct Replacement {
    pub(super) slide: u64,
    pub(super) owner: u64,
    pub(super) storage: u64,
    pub(super) text: String,
    pub(super) matches: Vec<Range<usize>>,
}

impl Edit<'_> {
    /// Stage a literal replacement on a shape, text box, or a group's children.
    /// The visitor returns the new text and the original UTF-16 match ranges
    /// for each changed storage. Return `None` to leave a storage unchanged.
    ///
    /// # Errors
    ///
    /// Propagates visitor errors and refuses unsupported group members,
    /// shared text, or edits beyond the package limits.
    pub fn replace_text_matches<E: From<Error>>(
        &mut self,
        slide: SlideSelector<'_>,
        drawable: DrawableSelector,
        visit: &mut dyn FnMut(&str) -> Result<Option<(String, Vec<Range<usize>>)>, E>,
    ) -> Result<(), E> {
        let (selected, item) = self.drawable(slide, drawable)?;
        let slide = selected.identifier;
        let source = self.source;
        let mut pending = Vec::new();
        let mut stage = |route: Result<(u64, u64), Unsupported>, text: &str| -> Result<(), E> {
            if let Some((text, matches)) = visit(text)? {
                let (owner, storage) =
                    route.map_err(|reason| Error::Refused(Refusal::Unsupported { reason }))?;
                if matches.is_empty() {
                    return Err(Error::Refused(Refusal::InvalidSpan).into());
                }
                let maximum = source.semantic_limits().max_text_bytes();
                if text.len() > maximum {
                    return Err(Error::Limit {
                        kind: super::LimitKind::TextBytes,
                        observed: text.len() as u64,
                        maximum: maximum as u64,
                    }
                    .into());
                }
                pending.push(Operation::Replacement(Replacement {
                    slide,
                    owner,
                    storage,
                    text,
                    matches,
                }));
            }
            Ok(())
        };
        match item.kind {
            Kind::TextBox | Kind::Shape => {
                if let (Some(storage), Some(text)) = (item.storage, item.text.as_deref()) {
                    stage(Ok((item.identifier, storage)), text)?;
                }
            },
            Kind::Group => {
                let mut budget = SemanticBudget::new(source.semantic_limits());
                let record = source
                    .slide_record_at(selected.position.get())
                    .map_err(map_read_error)?
                    .ok_or(Error::InvalidSource)?;
                let graph =
                    Drawables::read(source, &[record], &mut budget).map_err(map_read_error)?;
                let group = graph.group(item.identifier).map_err(map_read_error)?;
                let wire = read_limits(source)?.wire;
                let mut tables = None;
                for child in group {
                    match *child {
                        GroupText::Storage {
                            id,
                            owner,
                            occurrences,
                        } => {
                            let before = inventory::storage_text(source, id, wire).map_err(lift)?;
                            let route = owner
                                .filter(|_| occurrences == 1)
                                .map(|owner| (owner, id))
                                .ok_or(Unsupported::ExternalReferences);
                            stage(route, &before)?;
                        },
                        GroupText::Table(id) => {
                            if tables.is_none() {
                                tables = Some(
                                    slide_table_cells::presentation_tables(
                                        source,
                                        &graph.tables,
                                        &mut budget,
                                        text_cells,
                                    )
                                    .map_err(map_read_error)?,
                                );
                            }
                            if let Some(value) = tables.as_ref().and_then(|tables| tables.get(&id))
                            {
                                stage(Err(Unsupported::TableStorage), value)?;
                            }
                        },
                    }
                }
            },
            kind => {
                return Err(Error::Refused(Refusal::Unsupported {
                    reason: Unsupported::Kind { kind },
                })
                .into());
            },
        }
        self.operations.extend(pending);
        Ok(())
    }
}

// Grouped tables have no writable cell route. Only literal text is
// searchable, so a cached result must not block a shape edit.
fn text_cells(table: &litchi_iwa_common::table::model::Table, limit: usize) -> Option<String> {
    use crate::slide::table::cells::Value;

    let mut text = String::new();
    for cell in table.iter_cells() {
        if let Value::Text(value) = cell.value() {
            let more = value.len().checked_add(usize::from(!text.is_empty()))?;
            if more > limit - text.len() {
                return None;
            }
            text.try_reserve(more).ok()?;
            if !text.is_empty() {
                text.push('\t');
            }
            text.push_str(value);
        }
    }
    Some(text)
}

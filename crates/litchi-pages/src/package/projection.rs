//! Read text-bearing attachments in body order, preserving UTF-16 anchors.
use litchi_numbers_wire::{table_data_list, table_sidecars};
use std::borrow::Cow;
use std::collections::HashSet;
use std::num::NonZeroU64;

use super::{
    Package, PackageError, PackageResult, RetainedTextBudget, body_drawable_graph as graph,
    body_drawable_text, table_cells,
};
use crate::body::Attachment;
use crate::footnote::body::Footnote;
use crate::header_footer::HeaderFooter;
use litchi_iwa_common::table::cell::value::{FormulaCachedValue, Value};
use litchi_iwa_common::table::read::{CommentAuthor, TableRead};

#[derive(Debug)]
pub(super) struct TextProjection<A = Attachment> {
    attachments: Box<[(usize, A)]>,
    pub(super) notes: Box<[Footnote]>,
    pub(super) regions: Box<[HeaderFooter]>,
}

impl RetainedTextBudget {
    fn charge_table(&mut self, table: &TableRead) -> PackageResult<()> {
        let mut retain = |value: &str| self.charge(value.len(), 0);
        retain(table.name())?;
        for header in table.column_headers().chain(table.row_headers()) {
            retain(header)?;
        }
        for cell in table.iter_cells() {
            if let Value::Text(s) | Value::Error(s) | Value::Formula(s) = cell.value() {
                retain(s)?;
            }
            if let Some(FormulaCachedValue::Text(s)) = cell.formula_cache() {
                retain(s)?;
            }
        }
        let mut comment_text = |text: &str, author: Option<&CommentAuthor>| {
            retain(text)?;
            if let Some(author) = author {
                retain(author.display_name().unwrap_or_default())?;
                retain(author.public_id().unwrap_or_default())?;
            }
            Ok::<_, PackageError>(())
        };
        for cell in table.comments() {
            let comment = cell.comment();
            comment_text(comment.text(), comment.author())?;
            for reply in comment.iter_replies() {
                comment_text(reply.text(), reply.author())?;
            }
        }
        Ok(())
    }
}

fn invalid() -> PackageError {
    PackageError::InvalidFormat("invalid Pages body attachment graph".into())
}

fn graph_error(error: graph::GraphError) -> PackageError {
    match error {
        graph::GraphError::InvalidSource => invalid(),
        graph::GraphError::Allocation { amount } => PackageError::Allocation { amount },
        graph::GraphError::Limit {
            observed, maximum, ..
        } => PackageError::PayloadLimit {
            observed: usize::try_from(observed).unwrap_or(usize::MAX),
            limit: usize::try_from(maximum).unwrap_or(usize::MAX),
        },
    }
}

fn text_limit(limit: usize) -> PackageError {
    PackageError::Limit {
        kind: crate::SemanticLimitKind::TextBytes.into(),
        observed: limit.saturating_add(1) as u64,
        maximum: limit as u64,
    }
}

impl From<table_cells::Error> for PackageError {
    fn from(error: table_cells::Error) -> Self {
        match error {
            table_cells::Error::Limit {
                observed, maximum, ..
            } => PackageError::PayloadLimit {
                observed: usize::try_from(observed).unwrap_or(usize::MAX),
                limit: usize::try_from(maximum).unwrap_or(usize::MAX),
            },
            table_cells::Error::Allocation { amount } => PackageError::Allocation { amount },
            _ => PackageError::InvalidFormat(error.to_string()),
        }
    }
}

fn display_table(table: &TableRead, remaining: &mut usize, limit: usize) -> PackageResult<String> {
    let display = table
        .table()
        .display_text(*remaining)
        .ok_or_else(|| text_limit(limit))?;
    *remaining -= display.len();
    Ok(display)
}

impl Package {
    /// Return text boxes and tables in reading order with their zero-based
    /// UTF-16 offsets in the body story. The positions refer to the original
    /// storage, before inserting any text for an attachment. Tables whose
    /// lists share segments with another table or have more than eight
    /// segment references in total are omitted from this projection.
    ///
    /// # Errors
    ///
    /// Returns a package error for an invalid attachment, an unreadable table
    /// or a resource limit. An incomplete graph yields no partial results.
    pub fn body_attachments(&self) -> PackageResult<&[(usize, Attachment)]> {
        Ok(&self.text_projection()?.attachments)
    }

    // Publish the components together. No accessor can cache a partial
    // projection or spend an independent allowance on a shared section name.
    pub(super) fn text_projection(&self) -> PackageResult<&TextProjection> {
        if let Some(projection) = self.state.projection.get() {
            return Ok(projection);
        }
        let projection =
            self.build_projection(Attachment::TextBox, |table| Ok(Attachment::Table(table)))?;
        Ok(self.state.projection.get_or_init(|| projection))
    }

    fn build_projection<A>(
        &self,
        from_text: impl Fn(String) -> A,
        from_table: impl FnMut(TableRead) -> PackageResult<A>,
    ) -> PackageResult<TextProjection<A>> {
        let limits = self.state.source.limits();
        let maximum =
            super::effective_text_limit(limits).min(self.state.semantic_limits.max_text_bytes());
        let mut text = RetainedTextBudget::new(maximum);
        for section in self.sections() {
            text.charge(
                section
                    .checked_retained_text_len()
                    .ok_or_else(|| text_limit(maximum))?,
                0,
            )?;
        }
        let attachments = self.read_attachments(&mut text, from_text, from_table)?;
        let notes = if self.state.body_tables.footnotes {
            super::project_body_footnotes_with_budget(
                self.state.source.components(),
                limits,
                super::effective_text_limit(limits),
                &mut text,
            )
            .map_err(super::map_body_storage_decode_error)?
        } else {
            Vec::new()
        };
        let regions = self.read_regions(&mut text)?;
        Ok(TextProjection {
            attachments: attachments.into_boxed_slice(),
            notes: notes.into_boxed_slice(),
            regions,
        })
    }

    fn read_attachments<A>(
        &self,
        retained: &mut RetainedTextBudget,
        from_text: impl Fn(String) -> A,
        mut from_table: impl FnMut(TableRead) -> PackageResult<A>,
    ) -> PackageResult<Vec<(usize, A)>> {
        if !self.state.body_tables.attachments {
            return Ok(Vec::new());
        }
        let mut budget = graph::Budget::new(self).map_err(graph_error)?;
        let index = graph::ObjectIndex::new(self, &mut budget).map_err(graph_error)?;
        let body = graph::resolve_body(&index, &mut budget).map_err(graph_error)?;
        let mut others = Vec::new();
        let mut models = Vec::new();
        let mut model_ids = HashSet::new();
        for anchor in &body.anchors {
            let object = index.get(anchor.drawable).map_err(graph_error)?.object;
            let at = anchor.character_index as usize;
            if let Some((_, info)) = index
                .selected(object, &[6000, 6003])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
            {
                // Resolve only the model edge here. Full table admission and
                // tile counting are reserved for the selected positions.
                let id = budget.table_model(&info.data).map_err(graph_error)?;
                if !model_ids.insert(id) {
                    return Err(invalid());
                }
                let model = index.get(id).map_err(graph_error)?.object;
                let (_, message) = index
                    .selected(model, &[6000, 6001])
                    .map_err(graph_error)?
                    .unique()
                    .map_err(|_| invalid())?
                    .ok_or_else(invalid)?;
                models
                    .try_reserve(1)
                    .map_err(|_| PackageError::Allocation { amount: 1 })?;
                models.push((at, message.data.as_slice()));
                continue;
            }
            others
                .try_reserve(1)
                .map_err(|_| PackageError::Allocation { amount: 1 })?;
            others.push((at, object));
        }
        drop(model_ids);
        let selected = table_sidecars::eligible_tables(
            models.iter().map(|(_, data)| *data),
            |id| {
                let object = index
                    .get(NonZeroU64::new(id).ok_or_else(invalid)?)
                    .map_err(graph_error)?
                    .object;
                let selection = index
                    .selected(
                        object,
                        &[
                            table_data_list::TABLE_DATA_LIST_MESSAGE_KIND,
                            table_data_list::NATIVE_TABLE_DATA_LIST_MESSAGE_KIND,
                        ],
                    )
                    .map_err(graph_error)?;
                Ok(selection
                    .candidates()
                    .iter()
                    .map(|m| table_data_list::Message::new(m.type_, &m.data)))
            },
            |e| PackageError::from(table_cells::map_common_wire_error(e)),
        )?;
        let tables: HashSet<_> = models
            .into_iter()
            .zip(selected)
            .filter_map(|((at, _), include)| include.then_some(at))
            .collect();
        if tables.is_empty() && others.is_empty() {
            return Ok(Vec::new());
        }
        let mut attachments = Vec::new();
        let mut seen = HashSet::new();
        for (at, object) in others {
            graph::validate_message_table(object).map_err(graph_error)?;
            let Some((message_index, shape)) = index
                .selected(object, &[graph::SHAPE_INFO_MESSAGE_TYPE])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
            else {
                continue;
            };
            graph::validate_message_metadata(object, message_index).map_err(graph_error)?;
            let Some(storage) =
                graph::inline_text_storage(&shape.data, body.root.body, &mut budget)
                    .map_err(graph_error)?
            else {
                continue;
            };
            if !seen.insert(storage) || storage == body.root.body {
                return Err(invalid());
            }
            let object = index.get(storage).map_err(graph_error)?.object;
            let (slot, message) = index
                .selected(object, &[2001, 2022])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
                .ok_or_else(invalid)?;
            graph::validate_message_metadata(object, slot).map_err(graph_error)?;
            budget.work(message.data.len()).map_err(graph_error)?;
            let limits =
                body_drawable_text::text_limits(self, message.data.len()).map_err(|_| invalid())?;
            let available = retained.maximum_bytes - retained.retained_bytes;
            let limits = litchi_iwa_text_wire::Limits::new(
                limits.max_message_bytes(),
                limits.max_fields(),
                limits.max_fragments(),
                limits.max_text_bytes().min(available.max(1)),
            )
            .map_err(|_| invalid())?;
            let text = litchi_iwa_text_wire::from_bytes(&message.data, limits)
                .map_err(|error| match error {
                    litchi_iwa_text_wire::Error::TooManyTextBytes { .. } => {
                        text_limit(retained.maximum_bytes)
                    },
                    _ => invalid(),
                })?
                .into_text();
            retained.charge(text.len(), 0)?;
            attachments.push((at, from_text(text)));
        }
        // The classification pass is complete. Do not keep its graph
        // and identity index alive while projecting the table cells.
        drop(body);
        drop(index);
        drop(seen);
        if !tables.is_empty() {
            attachments
                .try_reserve_exact(tables.len())
                .map_err(|_| PackageError::Allocation {
                    amount: tables.len(),
                })?;
            table_cells::inline_tables(self, &tables, |at, table| {
                retained.charge_table(&table)?;
                attachments.push((at, from_table(table)?));
                Ok(())
            })?;
            attachments.sort_unstable_by_key(|(at, _)| *at);
        }
        Ok(attachments)
    }

    /// The ordered blocks of [`Self::text`], one per section, then notes and
    /// nonempty header/footer slots. Sections without insertions borrow their
    /// body storage when possible.
    ///
    /// # Errors
    ///
    /// A malformed graph or exhausted text budget fails the whole projection.
    pub fn text_blocks(&self) -> PackageResult<Vec<Cow<'_, str>>> {
        let limit = self.state.semantic_limits.max_text_bytes();
        let projection = self.text_projection()?;
        // Retained strings are already charged. Bound the transient grid
        // displays separately, including generated dates and numbers.
        let mut display_bytes = limit;
        self.render_blocks(projection, |attachment| {
            Ok(match attachment {
                Attachment::TextBox(text) => Cow::Borrowed(text.as_str()),
                Attachment::Table(table) => {
                    Cow::Owned(display_table(table, &mut display_bytes, limit)?)
                },
            })
        })
    }

    /// Render text blocks for a single consumer. Inline tables can be
    /// discarded after rendering each one. No partial projection reaches
    /// the consumer if a later attachment fails validation.
    ///
    /// # Errors
    ///
    /// Reports the same attachment and resource failures as [Self::text].
    pub fn with_text_blocks<R>(
        &self,
        consume: impl FnOnce(Vec<Cow<'_, str>>) -> R,
    ) -> PackageResult<R> {
        // Reuse a small attachment projection across text, Markdown and
        // structured queries. Stop counting as soon as a batch warrants
        // streaming. The graph walk still validates every declared anchor.
        const SMALL_STORY: usize = 8;
        let large_batch = || {
            self.sections()
                .iter()
                .flat_map(|s| s.text_storages())
                .flat_map(|storage| storage.text().matches('\u{fffc}'))
                .nth(SMALL_STORY)
                .is_some()
        };
        if !self.state.body_tables.attachments
            || self.state.projection.get().is_some()
            || !large_batch()
        {
            return Ok(consume(self.text_blocks()?));
        }
        let limit = self.state.semantic_limits.max_text_bytes();
        let mut remaining = limit;
        let projection = self.build_projection(std::convert::identity, |table| {
            display_table(&table, &mut remaining, limit)
        })?;
        Ok(consume(self.render_blocks(&projection, |text| {
            Ok(Cow::Borrowed(text.as_str()))
        })?))
    }

    fn render_blocks<'a, A>(
        &'a self,
        projection: &'a TextProjection<A>,
        mut display: impl FnMut(&'a A) -> PackageResult<Cow<'a, str>>,
    ) -> PackageResult<Vec<Cow<'a, str>>> {
        let mut blocks = Vec::new();
        let mut attachments = projection.attachments.iter().peekable();
        let mut utf16 = 0;
        for section in self.sections() {
            let body = section
                .body_text()
                .map(Cow::Borrowed)
                .unwrap_or_else(|| Cow::Owned(section.plain_text()));
            if attachments.peek().is_none() {
                blocks.push(body);
                continue;
            }
            let mut next = 0;
            let mut output = String::new();
            for (byte, ch) in body.char_indices() {
                if ch == '\u{fffc}'
                    && let Some((_, attachment)) = attachments.next_if(|(at, _)| *at == utf16)
                {
                    let text = display(attachment)?;
                    if !text.is_empty() {
                        let end = byte + ch.len_utf8();
                        let closing_break =
                            !body[end..].is_empty() && !body[end..].starts_with('\n');
                        output.push_str(&body[next..end]);
                        output.push('\n');
                        output.push_str(&text);
                        if closing_break {
                            output.push('\n');
                        }
                        next = end;
                    }
                }
                utf16 += ch.len_utf16();
            }
            utf16 += 1; // The native section break occupies one code unit.
            if next == 0 {
                blocks.push(body);
            } else {
                output.push_str(&body[next..]);
                blocks.push(Cow::Owned(output));
            }
        }
        if attachments.next().is_some() {
            return Err(invalid());
        }
        for note in &projection.notes {
            if !note.text.is_empty() {
                blocks.push(Cow::Borrowed(note.text.as_ref()));
            }
        }
        for region in &projection.regions {
            if !region.is_empty() {
                blocks.push(Cow::Borrowed(region.text()));
            }
        }
        Ok(blocks)
    }

    pub(super) fn project_text(&self) -> PackageResult<String> {
        self.with_text_blocks(|mut blocks| {
            if blocks.len() == 1 {
                return blocks.remove(0).into_owned();
            }
            blocks.join("\n")
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn short_body_projection_reuses_the_validated_tables() -> PackageResult<()> {
        let package = Package::from_bytes(include_bytes!(
            "../../../../test-data/iwork/pages/body-table-cells-native.pages"
        ))?;
        let plain = package.text()?;
        let cached = package.state.projection.get().expect("cached short body");
        assert!(!cached.attachments.is_empty());
        assert!(std::ptr::eq(
            package.body_attachments()?,
            cached.attachments.as_ref()
        ));
        assert_eq!(package.with_text_blocks(|blocks| blocks.join("\n"))?, plain);
        Ok(())
    }
}

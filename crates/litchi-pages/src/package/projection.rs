//! Project inline attachments by UTF-16 position and floating objects by page.
mod floating;

pub(super) use floating::Floating;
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
use litchi_iwa_common::table::model::FormulaResult;
use litchi_iwa_common::table::read::{CommentAuthor, TableRead};

#[derive(Debug)]
pub(super) struct TextProjection<A = Attachment> {
    attachments: Box<[(usize, A)]>,
    non_text: Box<[usize]>,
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
            match cell.formula_result() {
                Some(FormulaResult::Value(FormulaCachedValue::Text(s))) => retain(s)?,
                Some(FormulaResult::Error(Some(s))) => retain(s)?,
                _ => {},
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

/// Map a shape-text decode failure. Resource limits fail the read, so a
/// caller that skips malformed shapes never hides an oversized one.
fn shape_text_error(error: litchi_iwa_text_wire::Error, max_text_bytes: usize) -> PackageError {
    use litchi_iwa_text_wire::Error;
    match error {
        Error::TooManyTextBytes { .. } | Error::TextLengthOverflow => text_limit(max_text_bytes),
        // Each fragment is one root field, so too many fragments usually
        // surfaces as the wire field-count limit.
        Error::TooManyFragments { actual, limit }
        | Error::Common(litchi_iwa_common::Error::LimitExceeded {
            observed: actual,
            limit,
            ..
        }) => PackageError::PayloadLimit {
            observed: actual,
            limit,
        },
        Error::Common(litchi_iwa_common::Error::Allocation { amount, .. }) => {
            PackageError::Allocation { amount }
        },
        _ => invalid(),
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

fn eligible_tables<'a>(
    index: &graph::ObjectIndex<'a>,
    models: impl IntoIterator<Item = &'a [u8]>,
) -> PackageResult<Vec<bool>> {
    table_sidecars::eligible_tables(
        models,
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
    )
}

fn display_table(table: &TableRead, remaining: &mut usize, limit: usize) -> PackageResult<String> {
    let display = table
        .table()
        .display_text(*remaining)
        .ok_or_else(|| text_limit(limit))?;
    *remaining -= display.len();
    Ok(display)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Markers {
    Preserve,
    Replace,
}

fn append_body(output: &mut String, run: &str, follows_block: bool) {
    if run.is_empty() {
        return;
    }
    if follows_block {
        if !output.ends_with('\n') && !run.starts_with('\n') {
            output.push('\n');
        }
    } else if run.starts_with(char::is_alphanumeric)
        && output.ends_with(|c: char| !c.is_whitespace())
    {
        output.push(' ');
    }
    output.push_str(run);
}

impl Package {
    /// Return text boxes, shapes with text and tables in reading order with their zero-based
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
        let projection = self.build_projection(
            |text, text_box| {
                if text_box {
                    Attachment::TextBox(text)
                } else {
                    Attachment::Shape(text)
                }
            },
            |table| Ok(Attachment::Table(table)),
        )?;
        Ok(self.state.projection.get_or_init(|| projection))
    }

    fn build_projection<A>(
        &self,
        from_text: impl Fn(String, bool) -> A,
        from_table: impl FnMut(TableRead) -> PackageResult<A>,
    ) -> PackageResult<TextProjection<A>> {
        let limits = self.state.source.limits();
        let maximum =
            super::effective_text_limit(limits).min(self.state.semantic_limits.max_text_bytes());
        let mut text = RetainedTextBudget::new(maximum);
        text.charge(self.floating()?.retained_bytes, 0)?;
        for section in self.sections() {
            text.charge(
                section
                    .checked_retained_text_len()
                    .ok_or_else(|| text_limit(maximum))?,
                0,
            )?;
        }
        let mut non_text = Vec::new();
        let attachments = self.read_attachments(&mut text, &mut non_text, from_text, from_table)?;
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
            non_text: non_text.into_boxed_slice(),
            notes: notes.into_boxed_slice(),
            regions,
        })
    }

    fn read_shape_text(
        &self,
        storage: NonZeroU64,
        index: &graph::ObjectIndex<'_>,
        budget: &mut graph::Budget,
        retained: &mut RetainedTextBudget,
    ) -> PackageResult<String> {
        let object = index.get(storage).map_err(graph_error)?.object;
        let (slot, message) = index
            .selected(object, &[2001, 2022])
            .map_err(graph_error)?
            .unique()
            .map_err(|_| invalid())?
            .ok_or_else(invalid)?;
        graph::validate_message_metadata(object, slot).map_err(graph_error)?;
        budget.work(message.data.len()).map_err(graph_error)?;
        let available = retained.maximum_bytes - retained.retained_bytes;
        let limits = body_drawable_text::text_limits(self, message.data.len(), available)
            .map_err(|_| invalid())?;
        let text = litchi_iwa_text_wire::from_bytes(&message.data, limits)
            .map_err(|error| shape_text_error(error, retained.maximum_bytes))?
            .into_text();
        retained.charge(text.len(), 0)?;
        Ok(text)
    }

    fn read_attachments<A>(
        &self,
        retained: &mut RetainedTextBudget,
        non_text: &mut Vec<usize>,
        from_text: impl Fn(String, bool) -> A,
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
        let selected = eligible_tables(&index, models.iter().map(|(_, data)| *data))?;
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
        // Preserve the distinction between a validated non-text anchor
        // and a literal U+FFFC in any of the stored strings.
        let mut skip = |at| -> PackageResult<()> {
            non_text
                .try_reserve(1)
                .map_err(|_| PackageError::Allocation { amount: 1 })?;
            non_text.push(at);
            Ok(())
        };
        for (at, object) in others {
            graph::validate_message_table(object).map_err(graph_error)?;
            let Some((message_index, shape)) = index
                .selected(object, &[graph::SHAPE_INFO_MESSAGE_TYPE])
                .map_err(graph_error)?
                .unique()
                .map_err(|_| invalid())?
            else {
                skip(at)?;
                continue;
            };
            graph::validate_message_metadata(object, message_index).map_err(graph_error)?;
            let Some(storage) =
                graph::inline_text_storage(&shape.data, body.root.body, &mut budget)
                    .map_err(graph_error)?
            else {
                skip(at)?;
                continue;
            };
            let graph::ShapeStorage {
                identifier: storage,
                text_box,
            } = storage;
            if !seen.insert(storage) || storage == body.root.body {
                return Err(invalid());
            }
            let text = self.read_shape_text(storage, &index, &mut budget, retained)?;
            attachments.push((at, from_text(text, text_box)));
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

    /// The ordered blocks of [`Self::text`], one per section, then page
    /// objects, notes and nonempty header/footer slots. Sections without insertions borrow their
    /// body storage when possible.
    ///
    /// # Errors
    ///
    /// A malformed graph or exhausted text budget fails the whole projection.
    pub fn text_blocks(&self) -> PackageResult<Vec<Cow<'_, str>>> {
        self.blocks(Markers::Preserve)
    }

    fn blocks(&self, markers: Markers) -> PackageResult<Vec<Cow<'_, str>>> {
        let limit = self.state.semantic_limits.max_text_bytes();
        let projection = self.text_projection()?;
        // Retained strings are already charged. Bound the transient grid
        // displays separately, including generated dates and numbers.
        let mut display_bytes = limit;
        self.render_blocks(projection, markers, |attachment| {
            Ok(match attachment {
                Attachment::Shape(text) | Attachment::TextBox(text) => Cow::Borrowed(text.as_str()),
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
        self.with_blocks(Markers::Preserve, consume)
    }

    /// Render sections, notes and nonempty header and footer slots for export.
    /// Replace anchored objects with their text and separate words around
    /// images. Literal object replacement characters remain unchanged.
    /// As with [Self::text_blocks], check [Self::body_is_enabled] before
    /// presenting a stored section as flowing text.
    ///
    /// # Errors
    ///
    /// Reports the same attachment and resource failures as [Self::text].
    pub fn with_visible_text_blocks<R>(
        &self,
        consume: impl FnOnce(Vec<Cow<'_, str>>) -> R,
    ) -> PackageResult<R> {
        self.with_blocks(Markers::Replace, consume)
    }

    fn with_blocks<R>(
        &self,
        markers: Markers,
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
            return Ok(consume(self.blocks(markers)?));
        }
        let limit = self.state.semantic_limits.max_text_bytes();
        let mut remaining = limit;
        let projection = self.build_projection(
            |text, _| text,
            |table| display_table(&table, &mut remaining, limit),
        )?;
        Ok(consume(self.render_blocks(
            &projection,
            markers,
            |text| Ok(Cow::Borrowed(text.as_str())),
        )?))
    }

    fn render_blocks<'a, A>(
        &'a self,
        projection: &'a TextProjection<A>,
        markers: Markers,
        mut display: impl FnMut(&'a A) -> PackageResult<Cow<'a, str>>,
    ) -> PackageResult<Vec<Cow<'a, str>>> {
        let mut blocks = Vec::new();
        let mut attachments = projection.attachments.iter().peekable();
        let skipped = if markers == Markers::Replace {
            &*projection.non_text
        } else {
            &[]
        };
        let mut skipped = skipped.iter().copied().peekable();
        let mut utf16 = 0;
        for section in self.sections() {
            let body = section
                .body_text()
                .map(Cow::Borrowed)
                .unwrap_or_else(|| Cow::Owned(section.plain_text()));
            if attachments.peek().is_none() && skipped.peek().is_none() {
                blocks.push(body);
                continue;
            }
            let mut next = 0;
            let mut output = String::new();
            let mut follows_block = false;
            for (byte, ch) in body.char_indices() {
                if ch == '\u{fffc}' {
                    let end = byte + ch.len_utf8();
                    let text = if let Some((_, item)) = attachments.next_if(|(at, _)| *at == utf16)
                    {
                        display(item)?
                    } else if skipped.next_if_eq(&utf16).is_some() {
                        Cow::Borrowed("")
                    } else {
                        utf16 += 1;
                        continue;
                    };
                    if markers == Markers::Replace {
                        let run = &body[next..byte];
                        append_body(&mut output, run, follows_block);
                        if !run.is_empty() {
                            follows_block = false;
                        }
                        if !text.is_empty() {
                            if !output.is_empty() && !output.ends_with('\n') {
                                output.push('\n');
                            }
                            output.push_str(&text);
                            follows_block = true;
                        }
                        next = end;
                    } else if !text.is_empty() {
                        output.push_str(&body[next..end]);
                        output.push('\n');
                        output.push_str(&text);
                        if !body[end..].is_empty() && !body[end..].starts_with('\n') {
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
                if markers == Markers::Replace {
                    append_body(&mut output, &body[next..], follows_block);
                } else {
                    output.push_str(&body[next..]);
                }
                blocks.push(Cow::Owned(output));
            }
        }
        if attachments.next().is_some() || skipped.next().is_some() {
            return Err(invalid());
        }
        self.append_page_blocks(&mut blocks)?;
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

    /// Read page-positioned text blocks without consulting body attachments.
    ///
    /// # Errors
    ///
    /// Reports the same failures as [Self::page_drawables].
    pub fn page_text_blocks(&self) -> PackageResult<Vec<Cow<'_, str>>> {
        let mut blocks = Vec::new();
        self.append_page_blocks(&mut blocks)?;
        Ok(blocks)
    }

    fn append_page_blocks<'a>(&'a self, blocks: &mut Vec<Cow<'a, str>>) -> PackageResult<()> {
        use crate::drawable::PageDrawable;
        let drawings = self.page_drawables()?;
        blocks
            .try_reserve(drawings.len())
            .map_err(|_| PackageError::Allocation {
                amount: drawings.len(),
            })?;
        let limit = self.state.semantic_limits.max_text_bytes();
        let mut remaining = limit;
        for (_, item) in drawings {
            let text = match item {
                PageDrawable::Shape(text) | PageDrawable::TextBox(text) => {
                    Cow::Borrowed(text.as_str())
                },
                PageDrawable::Table { cells: table, .. } => {
                    Cow::Owned(display_table(table, &mut remaining, limit)?)
                },
            };
            if !text.is_empty() {
                blocks.push(text);
            }
        }
        Ok(())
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

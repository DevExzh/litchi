//! Read text-bearing attachments in body order, preserving UTF-16 anchors.
use std::borrow::Cow;
use std::collections::HashSet;

use super::{
    Package, PackageError, PackageResult, body_drawable_graph as graph, body_drawable_text,
    table_cells,
};
use crate::body::Attachment;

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

impl Package {
    /// Return text boxes and tables in reading order with their zero-based
    /// UTF-16 offsets in the body story. The positions refer to the original
    /// storage, before inserting any text for an attachment.
    ///
    /// # Errors
    ///
    /// Returns a package error for an invalid attachment, an unreadable table
    /// or a resource limit. An incomplete graph yields no partial results.
    pub fn body_attachments(&self) -> PackageResult<&[(usize, Attachment)]> {
        if let Some(attachments) = self.state.attachments.get() {
            return Ok(attachments);
        }
        let attachments = self.read_attachments()?;
        Ok(self
            .state
            .attachments
            .get_or_init(|| attachments.into_boxed_slice()))
    }

    fn read_attachments(&self) -> PackageResult<Vec<(usize, Attachment)>> {
        if !self.sections().iter().any(|s| {
            s.text_storages()
                .iter()
                .any(|t| t.text().contains('\u{fffc}'))
        }) {
            return Ok(Vec::new());
        }
        let mut budget = graph::Budget::new(self).map_err(graph_error)?;
        let index = graph::ObjectIndex::new(self, &mut budget).map_err(graph_error)?;
        let body = graph::resolve_body(&index, &mut budget).map_err(graph_error)?;
        let mut attachments = Vec::new();
        let mut tables = HashSet::new();
        let mut seen = HashSet::new();
        let mut remaining = self.state.semantic_limits.max_text_bytes();
        for anchor in &body.anchors {
            let object = index.get(anchor.drawable).map_err(graph_error)?.object;
            let at = anchor.character_index as usize;
            if object
                .messages
                .iter()
                .any(|m| matches!(m.type_, 6_000 | 6_003))
            {
                tables.insert(at);
                continue;
            }
            let Some((message_index, shape)) =
                graph::unique_optional_message(object, graph::SHAPE_INFO_MESSAGE_TYPE)
                    .map_err(graph_error)?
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
            let (slot, message) =
                body_drawable_text::storage_message(object).map_err(|_| invalid())?;
            graph::validate_message_metadata(object, slot).map_err(graph_error)?;
            budget.work(message.data.len()).map_err(graph_error)?;
            let limits =
                body_drawable_text::text_limits(self, message.data.len()).map_err(|_| invalid())?;
            let text = litchi_iwa_text_wire::from_bytes(&message.data, limits)
                .map_err(|_| invalid())?
                .into_text();
            remaining = remaining
                .checked_sub(text.len())
                .ok_or_else(|| text_limit(self.state.semantic_limits.max_text_bytes()))?;
            attachments.push((at, Attachment::TextBox(text)));
        }
        if !tables.is_empty() {
            let reads = table_cells::inline_tables(self, &tables).map_err(|error| match error {
                table_cells::Error::Limit {
                    observed, maximum, ..
                } => PackageError::PayloadLimit {
                    observed: usize::try_from(observed).unwrap_or(usize::MAX),
                    limit: usize::try_from(maximum).unwrap_or(usize::MAX),
                },
                table_cells::Error::Allocation { amount } => PackageError::Allocation { amount },
                _ => PackageError::InvalidFormat(error.to_string()),
            })?;
            attachments.extend(
                reads
                    .into_iter()
                    .map(|(at, table)| (at, Attachment::Table(table))),
            );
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
        let mut remaining = limit;
        let mut blocks = Vec::new();
        let mut attachments = self.body_attachments()?.iter().peekable();
        let mut utf16 = 0;
        let mut has_notes = false;
        for section in self.sections() {
            let body = section
                .body_text()
                .map(Cow::Borrowed)
                .unwrap_or_else(|| Cow::Owned(section.plain_text()));
            has_notes |= body.contains('\u{e}');
            remaining = remaining
                .checked_sub(body.len())
                .ok_or_else(|| text_limit(limit))?;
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
                    let text = match attachment {
                        Attachment::TextBox(text) => Cow::Borrowed(text.as_str()),
                        Attachment::Table(table) => Cow::Owned(
                            table
                                .table()
                                .display_text(remaining)
                                .ok_or_else(|| text_limit(limit))?,
                        ),
                    };
                    if !text.is_empty() {
                        let end = byte + ch.len_utf8();
                        let closing_break =
                            !body[end..].is_empty() && !body[end..].starts_with('\n');
                        let added = text.len() + 1 + usize::from(closing_break);
                        remaining = remaining
                            .checked_sub(added)
                            .ok_or_else(|| text_limit(limit))?;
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
        if has_notes {
            for note in self.body_footnotes()? {
                if !note.text.is_empty() {
                    remaining = remaining
                        .checked_sub(note.text.len())
                        .ok_or_else(|| text_limit(limit))?;
                    blocks.push(Cow::Owned(note.text.into_string()));
                }
            }
        }
        for region in self.header_footer_regions()? {
            if !region.is_empty() {
                remaining = remaining
                    .checked_sub(region.text_bytes())
                    .ok_or_else(|| text_limit(limit))?;
                blocks.push(Cow::Borrowed(region.text()));
            }
        }
        Ok(blocks)
    }

    pub(super) fn project_text(&self) -> PackageResult<String> {
        let mut blocks = self.text_blocks()?;
        if blocks.len() == 1 {
            return Ok(blocks.remove(0).into_owned());
        }
        Ok(blocks.join("\n"))
    }
}

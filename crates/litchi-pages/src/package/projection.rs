//! Read text-bearing attachments in body order, preserving UTF-16 anchors.
use std::collections::HashSet;

use super::{
    Package, PackageError, PackageResult, body_drawable_graph as graph, body_drawable_text,
    table_cells,
};
use crate::body::Attachment;

fn invalid() -> PackageError {
    PackageError::InvalidFormat("invalid Pages body attachment graph".into())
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
        let mut budget = graph::Budget::new(self).map_err(|_| invalid())?;
        let index = graph::ObjectIndex::new(self, &mut budget).map_err(|_| invalid())?;
        let body = graph::resolve_body(&index, &mut budget).map_err(|_| invalid())?;
        let mut attachments = Vec::new();
        let mut tables = HashSet::new();
        let mut seen = HashSet::new();
        let mut remaining = self.state.semantic_limits.max_text_bytes();
        for anchor in &body.anchors {
            let object = index.get(anchor.drawable).map_err(|_| invalid())?.object;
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
                    .map_err(|_| invalid())?
            else {
                continue;
            };
            graph::validate_message_metadata(object, message_index).map_err(|_| invalid())?;
            let Some(storage) =
                graph::inline_text_storage(&shape.data, body.root.body, &mut budget)
                    .map_err(|_| invalid())?
            else {
                continue;
            };
            if !seen.insert(storage) || storage == body.root.body {
                return Err(invalid());
            }
            let object = index.get(storage).map_err(|_| invalid())?.object;
            let (slot, message) =
                body_drawable_text::storage_message(object).map_err(|_| invalid())?;
            graph::validate_message_metadata(object, slot).map_err(|_| invalid())?;
            budget.work(message.data.len()).map_err(|_| invalid())?;
            let limits =
                body_drawable_text::text_limits(self, message.data.len()).map_err(|_| invalid())?;
            let text = litchi_iwa_text_wire::from_bytes(&message.data, limits)
                .map_err(|_| invalid())?
                .into_text();
            remaining = remaining.checked_sub(text.len()).ok_or_else(invalid)?;
            attachments.push((at, Attachment::TextBox(text)));
        }
        if !tables.is_empty() {
            let reads = table_cells::inline_tables(self, &tables)
                .map_err(|e| PackageError::InvalidFormat(e.to_string()))?;
            attachments.extend(
                reads
                    .into_iter()
                    .map(|(at, table)| (at, Attachment::Table(table))),
            );
            attachments.sort_unstable_by_key(|(at, _)| *at);
        }
        Ok(attachments)
    }

    pub(super) fn project_text(&self) -> String {
        let body = self.state.document.plain_text();
        let limit = self.state.semantic_limits.max_text_bytes();
        let mut remaining = limit.saturating_sub(body.len());
        let mut output = String::new();
        let mut next = 0;
        if let Ok(attachments) = self.body_attachments()
            && !attachments.is_empty()
        {
            let mut attachments = attachments.iter().peekable();
            let mut utf16 = 0;
            for (byte, ch) in body.char_indices() {
                if ch == '\u{fffc}'
                    && let Some((_, attachment)) = attachments.next_if(|(at, _)| *at == utf16)
                {
                    let text = match attachment {
                        Attachment::TextBox(text) => std::borrow::Cow::Borrowed(text.as_str()),
                        Attachment::Table(table) => std::borrow::Cow::Owned(
                            table.table().display_text(remaining).unwrap_or_default(),
                        ),
                    };
                    let end = byte + ch.len_utf8();
                    let closing_break = !body[end..].is_empty() && !body[end..].starts_with('\n');
                    let added = text.len() + 1 + usize::from(closing_break);
                    if !text.is_empty() && added <= remaining {
                        output.push_str(&body[next..end]);
                        output.push('\n');
                        output.push_str(&text);
                        if closing_break {
                            output.push('\n');
                        }
                        next = end;
                        remaining -= added;
                    }
                }
                utf16 += ch.len_utf16();
            }
        }
        if next == 0 {
            output = body;
        } else {
            output.push_str(&body[next..]);
        }
        let has_notes = output.contains('\u{e}');
        let mut append = |text: &str| {
            if !text.is_empty() && text.len() < limit.saturating_sub(output.len()) {
                if !output.is_empty() {
                    output.push('\n');
                }
                output.push_str(text);
            }
        };
        if has_notes && let Ok(notes) = self.body_footnotes() {
            for note in notes {
                append(&note.text);
            }
        }
        if let Ok(regions) = self.header_footer_regions() {
            for region in regions {
                append(region.text());
            }
        }
        output
    }
}

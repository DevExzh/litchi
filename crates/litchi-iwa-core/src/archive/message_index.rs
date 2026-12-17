//! Read-scoped selection of typed messages inside an indexed archive object.

use std::cell::RefCell;
use std::collections::HashMap;

use super::{Error, RawMessage, Result};

struct Kinds<'a> {
    source: &'a [RawMessage],
    spans: HashMap<u32, (usize, usize)>,
}

/// Lazily indexes all message types of each multi-message object in one pass.
/// The index borrows one immutable source and is discarded after the read.
/// An absent type is a cached negative result. Single messages need no index.
#[derive(Default)]
pub struct MessageIndex<'a> {
    objects: RefCell<HashMap<u64, Kinds<'a>>>,
}

impl<'a> MessageIndex<'a> {
    /// Select messages by type, preserving source order and duplicates.
    /// Callers must pass the same source object for every use of an identity.
    pub fn select(
        &self,
        id: u64,
        messages: &'a [RawMessage],
        kinds: &[u32],
    ) -> Result<Selection<'a>> {
        let mut scanned = messages.len();
        let span = if messages.len() <= 1 {
            messages
                .first()
                .filter(|m| kinds.contains(&m.type_))
                .map(|_| (0, 0))
        } else {
            let mut objects = self.objects.borrow_mut();
            if objects.contains_key(&id) {
                scanned = 0;
            } else {
                objects
                    .try_reserve(1)
                    .map_err(|_| Error::allocation("IWA message index", 1))?;
                let mut spans = HashMap::<u32, (usize, usize)>::new();
                for (i, message) in messages.iter().enumerate() {
                    spans
                        .try_reserve(1)
                        .map_err(|_| Error::allocation("IWA message types", 1))?;
                    spans.entry(message.type_).or_insert((i, i)).1 = i;
                }
                objects.insert(
                    id,
                    Kinds {
                        source: messages,
                        spans,
                    },
                );
            }
            let object = &objects[&id];
            if !std::ptr::eq(object.source, messages) {
                return Err(Error::invalid_archive(0, "ambiguous IWA message identity"));
            }
            kinds
                .iter()
                .filter_map(|kind| object.spans.get(kind).copied())
                .reduce(|a, b| (a.0.min(b.0), a.1.max(b.1)))
        };
        Ok(Selection {
            messages,
            span,
            scanned,
        })
    }
}

/// A borrowed selection. No native payload bytes are copied.
pub struct Selection<'a> {
    messages: &'a [RawMessage],
    span: Option<(usize, usize)>,
    scanned: usize,
}

impl<'a> Selection<'a> {
    /// Number of messages inspected while preparing this selection.
    pub const fn scanned(&self) -> usize {
        self.scanned
    }

    /// The smallest contiguous slice containing all matches. For multiple
    /// candidates, the consumer still filters by kind and checks its schema.
    pub fn candidates(&self) -> &'a [RawMessage] {
        self.span
            .map_or(&[], |(start, end)| &self.messages[start..=end])
    }

    /// Resolve a singular message, returning its original index as well as
    /// its payload. Multiple occurrences, including aliases, are ambiguous.
    pub fn unique(&self) -> Result<Option<(usize, &'a RawMessage)>> {
        match self.span {
            None => Ok(None),
            Some((start, end)) if start == end => Ok(Some((start, &self.messages[start]))),
            Some(_) => Err(Error::invalid_archive(0, "duplicate IWA message type")),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn repeated_unique_missing_and_conflicting_types_share_one_index() -> Result<()> {
        for count in [1024, 4096, 16384] {
            let mut messages = vec![
                RawMessage {
                    type_: 8888,
                    data: Vec::new()
                };
                count
            ];
            messages.push(RawMessage {
                type_: 42,
                data: vec![1],
            });
            messages.push(RawMessage {
                type_: 43,
                data: vec![2],
            });
            let index = MessageIndex::default();
            for _ in 0..count {
                assert_eq!(
                    index.select(7, &messages, &[42])?.unique()?.unwrap().0,
                    count
                );
                assert!(index.select(7, &messages, &[44])?.unique()?.is_none());
                assert!(index.select(7, &messages, &[8888])?.unique().is_err());
                assert!(index.select(7, &messages, &[42, 43])?.unique().is_err());
            }
            assert_eq!(index.objects.borrow().len(), 1);
            assert_eq!(index.objects.borrow()[&7].spans.len(), 3);
        }
        Ok(())
    }
}

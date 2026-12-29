//! Append list definitions without rewriting the source's existing tables.

use super::{Error, RunTables};
use crate::edit::header::InfoLayout;
use crate::list::{List, ListLevel, ListLevelType, ListOverride, ListOverrideTable, ListTable};
use crate::write::Writer;
use std::ops::Range;

const LIST_BYTES: usize = 2048;

#[derive(Default)]
pub(super) struct Lists {
    definitions: ListTable<'static>,
    overrides: ListOverrideTable,
    next: i32,
    definitions_in_use: std::collections::HashSet<i32>,
    unused: i32,
    unresolved: std::collections::HashSet<i32>,
}

impl RunTables {
    /// The nine-level template shared by numbered paragraphs and new definitions.
    pub fn list_template(id: i32, format: ListLevelType) -> List<'static> {
        let mut list = List::new(id);
        list.simple = false;
        list.hybrid = true;
        for n in 0..9 {
            let mut item = ListLevel::new(n);
            item.level_type = format;
            item.number_text = match format {
                ListLevelType::Bullet => "•".into(),
                ListLevelType::None => "".into(),
                _ => format!("{}.", char::from(n)).into(),
            };
            let indent = 720 * (1 + i32::from(n));
            item.left_indent = Some(indent);
            item.first_line_indent = Some(-360);
            item.tabs.push(indent);
            list.add_level(item);
        }
        list
    }

    /// Highest list or override ID in the source and staged additions, including
    /// unresolved references in headers, notes and table cells.
    ///
    /// # Errors
    /// Returns an error if the document header cannot be located.
    pub fn highest_list_override(&mut self) -> Result<i32, Error> {
        Ok(self.layout()?.highest_list)
    }

    /// Smallest free positive paragraph override, independently of the
    /// list definition IDs. Word uses compact numbers for these references.
    ///
    /// # Errors
    /// Refuses unreadable header tables or an exhausted override namespace.
    pub fn next_list_override(&mut self) -> Result<i32, Error> {
        let layout = self.layout()?;
        while layout.list_refs.contains(&layout.next_override) {
            layout.next_override = layout
                .next_override
                .checked_add(1)
                .ok_or(Error::unsupported_source("no free RTF list override"))?;
        }
        Ok(layout.next_override)
    }

    /// Upper bound on staged bytes after the next list, including any
    /// empty override slots needed to keep unresolved references unbound.
    ///
    /// # Errors
    /// Refuses unreadable header tables.
    pub fn staged_bytes_with_list(&mut self) -> Result<usize, Error> {
        let mut projected = self.staged_bytes().saturating_add(LIST_BYTES);
        let mut ordinal = self.source.list_overrides().len()
            + self
                .lists
                .as_ref()
                .map_or(0, |lists| lists.overrides.overrides().len())
            + 1;
        let refs = &self.layout()?.list_refs;
        while refs.contains(&(ordinal as i32)) {
            projected = projected.saturating_add(LIST_BYTES);
            ordinal += 1;
        }
        Ok(projected)
    }

    /// Stage a nine-level list and its override. The override number is
    /// the paragraph's \ls value. Word derives the counters from the levels.
    ///
    /// # Errors
    /// Refuses occupied IDs, invalid levels and exhausted list tables.
    pub fn add_list(&mut self, id: i32, bullet: bool, level: u8, start: i32) -> Result<(), Error> {
        if id <= 0 || level > 8 || start < 0 || self.layout()?.list_refs.contains(&id) {
            return Err(Error::unsupported_source(
                "invalid or occupied RTF list number, level or start",
            ));
        }
        // A missing override table would be inserted at the end of the
        // root header, before a misplaced list table. Name the unsupported
        // numbering property before publishing an unreadable candidate.
        let layout = self.layout()?;
        if layout.override_end.is_none()
            && layout.list_end.is_some_and(|end| end >= layout.insertion)
        {
            return Err(Error::unsupported_source(
                "the RTF list table lies outside the root header",
            ));
        }
        let lists = self.lists.get_or_insert_with(|| {
            let mut definitions_in_use = std::collections::HashSet::new();
            definitions_in_use.extend(self.source.lists().iter().map(|l| l.id));
            definitions_in_use.extend(self.source.list_overrides().iter().map(|l| l.list_id));
            // Keep unbound references free in both tables. Negative IDs
            // are reserved separately for unnumbered slots.
            let mut unresolved = self
                .layout
                .as_ref()
                .map(|l| l.list_refs.clone())
                .unwrap_or_default();
            for entry in self.source.list_overrides() {
                if entry.index > 0 {
                    unresolved.remove(&entry.index);
                }
            }

            Box::new(Lists {
                definitions_in_use,
                // Word refuses a definition with list ID -1. Allocate
                // downward starting at -2, skipping existing negative IDs.
                unused: -1,
                unresolved,
                ..Default::default()
            })
        });
        loop {
            lists.next = lists
                .next
                .checked_add(1)
                .ok_or(Error::unsupported_source("no free RTF list id"))?;
            if !lists.unresolved.contains(&lists.next)
                && !lists.definitions_in_use.contains(&lists.next)
            {
                break;
            }
        }
        // When there is no matching override Word also tries the one-based
        // position. An empty marker at that position keeps the original
        // paragraph unnumbered, without claiming its missing ID.
        let mut ordinal =
            self.source.list_overrides().len() + lists.overrides.overrides().len() + 1;
        while lists.unresolved.contains(&(ordinal as i32)) {
            loop {
                lists.unused -= 1;
                if !lists.unresolved.contains(&lists.unused)
                    && !lists.definitions_in_use.contains(&lists.unused)
                {
                    break;
                }
            }
            let mut empty = List::new(lists.unused);
            let mut marker = ListLevel::new(0);
            marker.level_type = ListLevelType::None;
            marker.follow = crate::ListFollow::Nothing;
            empty.add_level(marker);
            lists.overrides.add(ListOverride::new(empty.id, empty.id));
            lists.definitions.add(empty);
            ordinal += 1;
        }
        let format = if bullet {
            ListLevelType::Bullet
        } else {
            ListLevelType::Decimal
        };
        let mut list = Self::list_template(lists.next, format);
        if let Some(item) = list.levels.get_mut(usize::from(level)) {
            item.start_at = start;
        }
        lists.overrides.add(ListOverride::new(id, list.id));
        lists.definitions.add(list);
        let definition = lists.next;
        let layout = self.layout()?;
        layout.list_refs.insert(id);
        layout.highest_list = layout.highest_list.max(id).max(definition);
        Ok(())
    }
}

impl Lists {
    pub(super) fn staged_bytes(&self) -> usize {
        self.definitions.lists().len().saturating_mul(LIST_BYTES)
    }

    pub(super) fn splice(
        self,
        layout: &InfoLayout,
        inserts: &mut Vec<(Range<usize>, Vec<u8>)>,
    ) -> Result<(), Error> {
        let mut defs = Vec::new();
        let mut overrides = Vec::new();
        let mut writer = Writer::new(&mut defs);
        writer.new_list_markers = true;
        Writer::<dyn std::io::Write + '_>::write_list_table(&mut writer, &self.definitions)
            .map_err(|e| Error::Write(e.to_string()))?;
        Writer::<dyn std::io::Write + '_>::write_list_override_table(
            &mut Writer::new(&mut overrides),
            &self.overrides,
        )
        .map_err(|e| Error::Write(e.to_string()))?;
        for (end, word, mut group) in [
            (layout.list_end, br"{\*\listtable".as_slice(), defs),
            (
                layout.override_end,
                br"{\*\listoverridetable".as_slice(),
                overrides,
            ),
        ] {
            if group.is_empty() {
                continue;
            }
            if end.is_some() {
                group.drain(..word.len());
                group.pop();
            }
            let at = end.unwrap_or(layout.insertion);
            inserts.push((at..at, group));
        }
        Ok(())
    }
}

/// A new entry in one of the two RTF numbering tables.
#[derive(Debug)]
pub enum ListEntry {
    /// A reusable definition of one or more levels.
    Definition(List<'static>),
    /// A sequence of counters for an existing definition.
    Instance(ListOverride),
}

impl RunTables {
    /// Publish a new list definition or a numbered instance of an existing list.
    /// A zero ID requests the next unused positive ID.
    ///
    /// # Errors
    /// Rejects occupied numbers, missing definitions and changes to existing resources.
    pub fn add_numbering(mut self, entry: ListEntry) -> Result<crate::edit::Commit, Error> {
        let source = self.source.clone();
        crate::edit::ensure_changed_publication_allowed(&source)?;
        let mut staged = Lists::default();
        let bad = || {
            Error::unsupported_source(
                "choose a free list ID and an existing definition for each instance",
            )
        };
        let definition = matches!(entry, ListEntry::Definition(_));
        let id = match entry {
            ListEntry::Definition(mut list) => {
                if list.id == 0 {
                    list.id = self
                        .highest_list_override()?
                        .checked_add(1)
                        .ok_or_else(bad)?;
                    list.template_id = list.id;
                }
                let id = list.id;
                if id == -1
                    || source.lists().iter().any(|l| l.id == id)
                    || source.list_overrides().iter().any(|o| o.list_id == id)
                {
                    return Err(bad());
                }
                staged.definitions.add(list);
                id
            },
            ListEntry::Instance(mut instance) => {
                if instance.index == 0 {
                    instance.index = self.next_list_override()?;
                }
                let id = instance.index;
                if id <= 0
                    || self.layout()?.list_refs.contains(&id)
                    || !source.lists().iter().any(|l| l.id == instance.list_id)
                {
                    return Err(bad());
                }
                staged.overrides.add(instance);
                id
            },
        };
        self.lists = Some(Box::new(staged));
        let next = self.extend()?;
        if if definition {
            next.lists().last().is_none_or(|l| l.id != id)
        } else {
            next.list_overrides().last().is_none_or(|o| o.index != id)
        } {
            return Err(bad());
        }
        Ok(crate::edit::Commit::new(source, next, 1, Vec::new()))
    }
}

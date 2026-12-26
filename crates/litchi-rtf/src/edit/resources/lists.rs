//! Append list definitions without rewriting the source's existing tables.

use super::{Error, RunTables};
use crate::edit::header::InfoLayout;
use crate::list::{List, ListLevel, ListLevelType, ListOverride, ListOverrideTable, ListTable};
use crate::write::Writer;
use std::ops::Range;

#[derive(Default)]
pub(super) struct Lists {
    definitions: ListTable<'static>,
    overrides: ListOverrideTable,
    next: i32,
    unresolved: std::collections::HashSet<i32>,
}

impl RunTables {
    /// Highest list or override ID in the source and staged additions, including
    /// unresolved references in headers, notes and table cells.
    ///
    /// # Errors
    /// Returns an error if the document header cannot be located.
    pub fn highest_list_override(&mut self) -> Result<i32, Error> {
        Ok(self.layout()?.highest_list)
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
        let lists = self.lists.get_or_insert_with(|| {
            let next = self
                .source
                .lists()
                .iter()
                .map(|l| l.id)
                .max()
                .unwrap_or(0)
                .max(0);
            // Word can fall back to a definition when an override is
            // missing. Keep those numbers free in both tables.
            let mut unresolved = self
                .layout
                .as_ref()
                .map(|l| l.list_refs.clone())
                .unwrap_or_default();
            for entry in self.source.list_overrides() {
                unresolved.remove(&entry.index);
            }
            Box::new(Lists {
                next,
                unresolved,
                ..Default::default()
            })
        });
        loop {
            lists.next = lists
                .next
                .checked_add(1)
                .ok_or(Error::unsupported_source("no free RTF list id"))?;
            if !lists.unresolved.contains(&lists.next) {
                break;
            }
        }
        let mut list = List::new(lists.next);
        list.simple = false;
        list.hybrid = true;
        for n in 0..9 {
            let mut item = ListLevel::new(n);
            item.start_at = if n == level { start } else { 1 };
            if bullet {
                item.level_type = ListLevelType::Bullet;
                item.number_text = "•".into();
            } else {
                item.level_type = ListLevelType::Decimal;
                item.number_text = format!("{}.", char::from(n)).into();
            }
            let indent = 720 * (1 + i32::from(n));
            item.left_indent = Some(indent);
            item.first_line_indent = Some(-360);
            item.tabs.push(indent);
            list.add_level(item);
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
        self.definitions.lists().len().saturating_mul(2048)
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

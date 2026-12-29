//! Rewrite the list tables of a document together. Records that an edit does
//! not touch keep their bytes, unknown properties and flags included.
mod removal;

use super::{
    FileInformationBlock, Result, RevisionEditor, append_table_block, corrupted, fib_pair, slice,
};
use crate::parts::list_names::ListNamesTable;
use crate::parts::numbering::{ListRecords, ListTables};

const DEFINITIONS: usize = 73;
const INSTANCES: usize = 74;
const NAMES: usize = 91;
const TEMPLATES: usize = 96;

impl RevisionEditor {
    pub(crate) fn list_tables(&self) -> Result<ListTables> {
        ListTables::parse(&FileInformationBlock::parse(&self.word)?, &self.table)
    }

    pub(crate) fn list_records(&self) -> Result<ListRecords> {
        let (offset, length) = fib_pair(&self.word, DEFINITIONS)?;
        let (instances, size) = fib_pair(&self.word, INSTANCES)?;
        // In [MS-DOC] FibRgFcLcb97, lcbPlfLst counts the LSTFs and their
        // count, but none of the LVLs that follow them.
        let levels = if length == 0 {
            &[]
        } else {
            offset
                .checked_add(length)
                .and_then(|at| self.table.get(at as usize..))
                .ok_or_else(|| corrupted("PlfLst extends beyond the table stream"))?
        };
        let names = ListNamesTable::parse(&FileInformationBlock::parse(&self.word)?, &self.table)?;
        ListRecords::parse(
            slice(&self.table, offset, length, "PlfLst")?,
            levels,
            slice(&self.table, instances, size, "PlfLfo")?,
            names.map(|table| table.entries().to_vec()),
        )
    }

    /// Point the document at rewritten tables. The caller commits.
    pub(super) fn put_list_records(&mut self, records: &ListRecords) -> Result<()> {
        let (definitions, instances) = records.encode()?;
        let header = 2 + 28 * records.definitions.len();
        append_table_block(
            &mut self.word,
            &mut self.table,
            DEFINITIONS,
            &definitions[..header],
        )?;
        self.table.extend_from_slice(&definitions[header..]);
        append_table_block(&mut self.word, &mut self.table, INSTANCES, &instances)?;
        if let Some(names) = &records.names {
            let names = ListNamesTable::try_new(names.clone())?.to_bytes()?;
            append_table_block(&mut self.word, &mut self.table, NAMES, &names)?;
        }
        // The template codes run parallel to the definitions, as a table of
        // strings ([MS-DOC] 2.9.294). An empty one leaves the level formats
        // to the definition itself.
        let (offset, length) = fib_pair(&self.word, TEMPLATES)?;
        let mut codes = slice(&self.table, offset, length, "SttbRgtplc")?.to_vec();
        if let Some(count) = codes.get_mut(2..4) {
            let old = usize::from(u16::from_le_bytes([count[0], count[1]]));
            let new = records.definitions.len();
            if old < new {
                count.copy_from_slice(&(new as u16).to_le_bytes());
                codes.resize(codes.len() + 2 * (new - old), 0);
                append_table_block(&mut self.word, &mut self.table, TEMPLATES, &codes)?;
            }
        }
        let fib = FileInformationBlock::parse(&self.word)?;
        let tables = ListTables::parse(&fib, &self.table)?;
        if tables.structures().len() != records.definitions.len()
            || tables.overrides().len() != records.instances.len()
        {
            return Err(corrupted("cannot rewrite the DOC list tables"));
        }
        Ok(())
    }

    pub(crate) fn publish_lists(
        &mut self,
        records: &ListRecords,
        instances: &[usize],
        definitions: &[usize],
    ) -> Result<()> {
        let mut candidate = self.clone();
        candidate.remove_templates(definitions)?;
        candidate.renumber_instances(instances)?;
        candidate.put_list_records(records)?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }
}

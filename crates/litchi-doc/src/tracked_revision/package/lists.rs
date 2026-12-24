//! Rewrite the list tables of a document together. Records that an edit does
//! not touch keep their bytes, unknown properties and flags included.
use super::{
    FileInformationBlock, Result, RevisionEditor, append_table_block, corrupted, fib_pair, slice,
};
use crate::parts::numbering::{ListRecords, ListTables};
use crate::parts::{list_names::ListNamesTable, list_templates::ListTemplateTable};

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
        let fib = FileInformationBlock::parse(&self.word)?;
        // The template codes run parallel to the definitions. An empty entry
        // leaves the level formats to the definition itself.
        if let Some(table) = ListTemplateTable::parse(&fib, &self.table)?
            && table.len() < records.definitions.len()
        {
            let mut entries = table.entries().to_vec();
            entries.resize(records.definitions.len(), None);
            let codes = ListTemplateTable::try_new(entries)?.to_bytes()?;
            append_table_block(&mut self.word, &mut self.table, TEMPLATES, &codes)?;
        }
        let tables = ListTables::parse(&fib, &self.table)?;
        if tables.structures().len() != records.definitions.len()
            || tables.overrides().len() != records.instances.len()
        {
            return Err(corrupted("cannot rewrite the DOC list tables"));
        }
        Ok(())
    }

    pub(crate) fn publish_lists(&mut self, records: &ListRecords) -> Result<()> {
        let mut candidate = self.clone();
        candidate.put_list_records(records)?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }
}

//! Append the four parallel arrays together. In [MS-DOC] FibRgFcLcb97,
//! lcbPlfLst counts the LSTFs and their count, but excludes every LVL.
use super::{
    FileInformationBlock, Result, RevisionEditor, append_table_block, corrupted, fib_pair, slice,
};
use crate::parts::list_names::ListNamesTable;
use crate::parts::numbering::{ListChanges, ListLevelMetadata, ListTables, NewList, NumberFormat};
use crate::writer::numbering::{ListFormatOverride, ListLevel, ListStructure};

impl RevisionEditor {
    pub(crate) fn list_tables(&self) -> Result<ListTables> {
        ListTables::parse(&FileInformationBlock::parse(&self.word)?, &self.table)
    }

    pub(crate) fn check_list_growth(&self, tables: &ListTables) -> Result<Vec<String>> {
        let invalid = || corrupted("cannot extend the DOC list tables");
        let fib = FileInformationBlock::parse(&self.word)?;
        let n = tables.structures().len();
        let m = tables.overrides().len();
        let (a, len) = fib.get_table_pointer(73).ok_or_else(invalid)?;
        let (b, size) = fib.get_table_pointer(74).ok_or_else(invalid)?;
        let names = ListNamesTable::parse(&fib, &self.table)?.unwrap_or_default();
        if names.len() > n
            || fib.get_table_pointer(91).is_none()
            || (len != 0 || size != 0)
                && (len as usize != 2 + 28 * n
                    || (size as usize) < 4 + 20 * m
                    || a as usize + len as usize + tables.level_bytes() != b as usize)
        {
            return Err(invalid());
        }
        Ok(names.entries().to_vec())
    }

    pub(super) fn append_lists(&mut self, changes: &ListChanges) -> Result<()> {
        let invalid = || corrupted("cannot extend the DOC list tables");
        let lists = &changes.added;
        let tables = &changes.stored;
        let n = tables.structures().len();
        let m = tables.overrides().len();
        let (a, len) = fib_pair(&self.word, 73)?;
        let (b, size) = fib_pair(&self.word, 74)?;
        let mut header = vec![0; 2];
        let mut levels = Vec::new();
        let mut overrides = vec![0; 4];
        let mut data = Vec::new();
        let mut ids = std::collections::HashSet::new();
        if len != 0 {
            for def in tables.structures() {
                ids.insert(def.list_id);
                ids.insert(def.template_id);
            }
            for instance in tables.overrides() {
                ids.insert(instance.list_id);
            }
            let end = a.checked_add(len).ok_or_else(invalid)?;
            header.extend_from_slice(&slice(&self.table, a, len, "PlfLst")?[2..]);
            levels.extend_from_slice(slice(
                &self.table,
                end,
                b.checked_sub(end).ok_or_else(invalid)?,
                "LVL",
            )?);
            let lfo = slice(&self.table, b, size, "PlfLfo")?;
            overrides.extend_from_slice(&lfo[4..4 + 16 * m]);
            data.extend_from_slice(&lfo[4 + 16 * m..]);
        }
        let count = u16::try_from(n + lists.len()).map_err(|_| invalid())?;
        header[..2].copy_from_slice(&count.to_le_bytes());
        overrides[..4].copy_from_slice(
            &u32::try_from(m + lists.len())
                .map_err(|_| invalid())?
                .to_le_bytes(),
        );
        let mut next = (1..=i32::MAX as u32).filter(|id| !ids.contains(id));
        for &NewList {
            bullet,
            level: restart,
            start,
        } in lists
        {
            let id = next.next().ok_or_else(invalid)?;
            let mut def = ListStructure::new(id);
            def.template_id = next.find(|v| v % 2 == 0).ok_or_else(invalid)?;
            for i in 0..9u8 {
                let format = if bullet {
                    NumberFormat::Bullet
                } else {
                    NumberFormat::Arabic
                };
                let mut lvl = ListLevel::new(if i == restart { start.into() } else { 1 }, format);
                lvl.number_text = format!("%{}.", i + 1);
                let mut meta = ListLevelMetadata {
                    saved_indent: Some(360),
                    ..Default::default()
                };
                meta.placeholder_positions[0] = u8::from(!bullet);
                // Word writes both the physical and logical left and first-line indents.
                for (op, value) in [
                    (0x840fu16, 720 * i16::from(i + 1)),
                    (0x8411, -360),
                    (0x845e, 720 * i16::from(i + 1)),
                    (0x8460, -360),
                ] {
                    meta.paragraph_properties.extend(op.to_le_bytes());
                    meta.paragraph_properties.extend(value.to_le_bytes());
                }
                levels.extend(
                    lvl.to_bytes_with_metadata(Some(&meta))
                        .map_err(|_| invalid())?,
                );
                def.add_level(lvl);
            }
            header.extend(def.to_bytes());
            overrides.extend(ListFormatOverride::new(id, 0).to_bytes());
            data.extend(u32::MAX.to_le_bytes());
        }
        let mut names = changes.names.clone().ok_or_else(invalid)?;
        names.resize(count.into(), String::new());
        let names = ListNamesTable::try_new(names)?.to_bytes()?;
        append_table_block(&mut self.word, &mut self.table, 73, &header)?;
        self.table.extend(levels);
        overrides.extend(data);
        append_table_block(&mut self.word, &mut self.table, 74, &overrides)?;
        append_table_block(&mut self.word, &mut self.table, 91, &names)?;
        if self.list_tables()?.overrides().len() != m + lists.len() {
            return Err(invalid());
        }
        Ok(())
    }
}

impl RevisionEditor {
    /// Keep all other LFOData (including variable-length formatting LVLs)
    /// byte-identical. The LFO index is its position in the header array.
    pub(crate) fn write_list_override(
        &mut self,
        index: usize,
        definition: usize,
        starts: &[(u8, u32)],
    ) -> Result<bool> {
        use crate::writer::numbering::NumberingWriter;
        let invalid = || corrupted("invalid DOC numbering instance");
        let tables = self.list_tables()?;
        let def = tables.structures().get(definition).ok_or_else(invalid)?;
        let id = def.list_id;
        let count = tables.overrides().len();
        if index > count
            || index >= 2046
            || tables
                .find_structure(id)
                .is_none_or(|d| !std::ptr::eq(d, def))
        {
            return Err(invalid());
        }
        let (a, len) = fib_pair(&self.word, 73)?;
        let (b, size) = fib_pair(&self.word, 74)?;
        let lfo = slice(&self.table, b, size, "PlfLfo")?;
        let mut updated = lfo.to_vec();
        if let Some(old) = tables.overrides().get(index) {
            if !starts.is_empty() {
                return Err(invalid());
            }
            if old.list_id == id {
                return Ok(false);
            }
            // Retargeting must not orphan deeper paragraph or style references.
            if def.is_simple
                && tables
                    .find_structure(old.list_id)
                    .is_none_or(|d| !d.is_simple)
            {
                return Err(invalid());
            }
            let pos = 4 + 16 * index;
            updated[pos..pos + 4].copy_from_slice(&id.to_le_bytes());
        } else {
            if starts.iter().any(|(level, _)| def.level(*level).is_none()) {
                return Err(invalid());
            }
            let mut writer = NumberingWriter::new();
            let next = u32::try_from(index + 1).map_err(|_| invalid())?;
            writer
                .add_override_start_values(ListFormatOverride::new(id, next), starts)
                .map_err(|_| invalid())?;
            let record = writer.build_plflfo();
            let pos = 4 + 16 * count;
            if lfo.len() < pos {
                return Err(invalid());
            }
            updated[..4].copy_from_slice(&next.to_le_bytes());
            updated.truncate(pos);
            updated.extend_from_slice(&record[4..20]);
            updated.extend_from_slice(&lfo[pos..]);
            updated.extend_from_slice(&record[20..]);
        }
        let mut candidate = self.clone();
        let end = a.checked_add(len).ok_or_else(invalid)?;
        append_table_block(
            &mut candidate.word,
            &mut candidate.table,
            73,
            slice(&self.table, a, len, "PlfLst")?,
        )?;
        candidate.table.extend_from_slice(slice(
            &self.table,
            end,
            b.checked_sub(end).ok_or_else(invalid)?,
            "LVL",
        )?);
        append_table_block(&mut candidate.word, &mut candidate.table, 74, &updated)?;
        candidate.commit()?;
        *self = candidate;
        Ok(true)
    }
}

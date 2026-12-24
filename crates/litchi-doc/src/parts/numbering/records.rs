//! The list tables as separate raw records. An edit replaces single records,
//! so unknown properties and flags of the others survive.

use super::{ListTables, NumberFormat};
use crate::package::{Error, Result};

/// `sprmPIlfo` reserves 0x07FF and above ([MS-DOC] 2.6.2).
const MAX_INSTANCES: usize = 0x07FE;
const MAX_DEFINITIONS: usize = 0x7FF0;
const LEVEL_HEAD: usize = 28;
const NO_STYLE: [u8; 2] = 0x0FFFu16.to_le_bytes();

fn corrupted() -> Error {
    Error::Corrupted("the DOC list tables cannot be edited".to_owned())
}

fn take<'a>(data: &mut &'a [u8], len: usize) -> Result<&'a [u8]> {
    let (head, tail) = data.split_at_checked(len).ok_or_else(corrupted)?;
    *data = tail;
    Ok(head)
}

fn take_level<'a>(data: &mut &'a [u8]) -> Result<&'a [u8]> {
    let head = data.get(..LEVEL_HEAD).ok_or_else(corrupted)?;
    let text = LEVEL_HEAD + usize::from(head[24]) + usize::from(head[25]);
    let count = data.get(text..text + 2).ok_or_else(corrupted)?;
    let units = usize::from(u16::from_le_bytes([count[0], count[1]]));
    take(data, text + 2 + 2 * units)
}

/// One definition: its `LSTF` and either one or nine `LVL` records.
#[derive(Clone, PartialEq, Eq)]
pub(crate) struct ListRecord {
    pub(crate) head: [u8; 28],
    pub(crate) levels: Vec<Vec<u8>>,
}

/// One instance: its `LFO` and `LFOData`.
#[derive(Clone)]
pub(crate) struct InstanceRecord {
    pub(crate) head: [u8; 16],
    data: Vec<u8>,
}

#[derive(Clone)]
pub(crate) struct ListRecords {
    pub(crate) definitions: Vec<ListRecord>,
    pub(crate) instances: Vec<InstanceRecord>,
    /// Names parallel to the definitions, unless the document has none.
    pub(crate) names: Option<Vec<String>>,
    // Bytes that no instance claims.
    tail: Vec<u8>,
    // List and template identifiers in use, and the last new one.
    used: std::collections::HashSet<u32>,
}

/// A list that a paragraph assignment creates. One level can start at a
/// value of its own.
#[derive(Clone, Copy)]
pub(crate) struct NewList {
    pub(crate) bullet: bool,
    pub(crate) level: u8,
    pub(crate) start: u16,
}

/// The lists of paragraph assignments that are published together.
pub(crate) struct ListChanges {
    pub(crate) stored: ListTables,
    pub(crate) added: Vec<NewList>,
    /// The tables to extend, read for the first new list.
    pub(crate) records: Option<ListRecords>,
}

impl ListChanges {
    pub(crate) fn extended(&self) -> Result<ListRecords> {
        let mut records = self.records.clone().ok_or_else(corrupted)?;
        for list in &self.added {
            let mut record = ListRecord::template(list.bullet, false);
            if let Some(level) = record.levels.get_mut(usize::from(list.level)) {
                level[..2].copy_from_slice(&list.start.to_le_bytes());
            }
            let definition = records.push_definition(record)?;
            records.push_instance(definition, &[])?;
        }
        Ok(records)
    }
}

impl ListRecord {
    /// Nine levels as Word processors create them: the number or bullet
    /// changes with the level, and each level is indented by half an inch.
    pub(crate) fn template(bullet: bool, simple: bool) -> Self {
        let mut head = [0; 28];
        for style in head[8..26].as_chunks_mut::<2>().0 {
            *style = NO_STYLE;
        }
        let mut record = Self {
            head,
            levels: Vec::new(),
        };
        record.set_simple(simple, bullet);
        record
    }

    pub(crate) fn simple(&self) -> bool {
        self.head[26] & 1 != 0
    }

    pub(crate) fn hybrid(&self) -> bool {
        self.head[26] & 0x10 != 0
    }

    pub(crate) fn set_hybrid(&mut self, hybrid: bool) {
        self.head[26] = self.head[26] & !0x10 | u8::from(hybrid) << 4;
    }

    /// Change between one and nine levels. Missing levels take the template.
    pub(crate) fn set_simple(&mut self, simple: bool, bullet: bool) {
        self.head[26] = self.head[26] & !1 | u8::from(simple);
        self.levels.truncate(if simple { 1 } else { 9 });
        for level in self.levels.len()..if simple { 1 } else { 9 } {
            self.levels.push(level_template(level as u8, bullet, true));
        }
    }

    pub(crate) fn list_id(&self) -> u32 {
        u32::from_le_bytes([self.head[0], self.head[1], self.head[2], self.head[3]])
    }
}

/// One `LVL`, with or without the indents of the template.
pub(crate) fn level_template(level: u8, bullet: bool, indented: bool) -> Vec<u8> {
    let mut data = vec![0; LEVEL_HEAD];
    data[0] = 1;
    let step = usize::from(level % 3);
    data[4] = if bullet {
        NumberFormat::Bullet
    } else {
        [
            NumberFormat::Arabic,
            NumberFormat::LowerLetter,
            NumberFormat::LowerRoman,
        ][step]
    } as u8;
    if indented {
        // Word stores the physical and the logical form of both indents.
        let left = 720 * (i16::from(level) + 1);
        for (op, value) in [
            (0x840f_u16, left),
            (0x8411, -360),
            (0x845e, left),
            (0x8460, -360),
        ] {
            data.extend(op.to_le_bytes());
            data.extend(value.to_le_bytes());
        }
        data[25] = 16;
    }
    let units: &[u16] = if bullet {
        &[default_bullet(level)]
    } else {
        data[6] = 1;
        &[u16::from(level), u16::from(b'.')]
    };
    data.extend((units.len() as u16).to_le_bytes());
    for unit in units {
        data.extend(unit.to_le_bytes());
    }
    data
}

pub(crate) fn default_bullet(level: u8) -> u16 {
    [0x2022, 0x25E6, 0x25AA][usize::from(level % 3)]
}

impl ListRecords {
    /// Split the `PlfLst`, the `LVL` array after it and the `PlfLfo`.
    pub(crate) fn parse(
        definitions: &[u8],
        mut levels: &[u8],
        mut instances: &[u8],
        names: Option<Vec<String>>,
    ) -> Result<Self> {
        let mut records = Self {
            definitions: Vec::new(),
            instances: Vec::new(),
            names,
            tail: Vec::new(),
            used: Default::default(),
        };
        if let Some((count, heads)) = definitions.split_first_chunk::<2>() {
            let count = usize::from(u16::from_le_bytes(*count));
            let (heads, []) = heads.as_chunks::<28>() else {
                return Err(corrupted());
            };
            if heads.len() != count {
                return Err(corrupted());
            }
            for &head in heads {
                let count = if head[26] & 1 != 0 { 1 } else { 9 };
                let levels = (0..count)
                    .map(|_| take_level(&mut levels).map(<[u8]>::to_vec))
                    .collect::<Result<_>>()?;
                records.definitions.push(ListRecord { head, levels });
            }
        }
        if !instances.is_empty() {
            let count = take(&mut instances, 4)?;
            let count = u32::from_le_bytes([count[0], count[1], count[2], count[3]]) as usize;
            let heads = take(&mut instances, count.checked_mul(16).ok_or_else(corrupted)?)?;
            for &head in heads.as_chunks::<16>().0 {
                let start = instances;
                take(&mut instances, 4)?;
                for _ in 0..head[12] {
                    let level = take(&mut instances, 8)?;
                    if level[4] & 0x20 != 0 {
                        take_level(&mut instances)?;
                    }
                }
                let data = start[..start.len() - instances.len()].to_vec();
                records.instances.push(InstanceRecord { head, data });
            }
            records.tail = instances.to_vec();
        }
        if records
            .names
            .as_ref()
            .is_some_and(|names| names.len() > records.definitions.len())
        {
            return Err(corrupted());
        }
        for definition in &records.definitions {
            for id in definition.head[..8].as_chunks::<4>().0 {
                records.used.insert(u32::from_le_bytes(*id));
            }
        }
        for instance in &records.instances {
            records.used.insert(instance.list_id());
        }
        Ok(records)
    }

    /// The `PlfLst` followed by its `LVL` records, and the `PlfLfo`.
    pub(crate) fn encode(&self) -> Result<(Vec<u8>, Vec<u8>)> {
        let count = u16::try_from(self.definitions.len()).map_err(|_error| corrupted())?;
        let mut definitions = count.to_le_bytes().to_vec();
        for record in &self.definitions {
            definitions.extend_from_slice(&record.head);
        }
        for level in self.definitions.iter().flat_map(|record| &record.levels) {
            definitions.extend_from_slice(level);
        }
        let count = u32::try_from(self.instances.len()).map_err(|_error| corrupted())?;
        let mut instances = count.to_le_bytes().to_vec();
        for record in &self.instances {
            instances.extend_from_slice(&record.head);
        }
        for record in &self.instances {
            instances.extend_from_slice(&record.data);
        }
        instances.extend_from_slice(&self.tail);
        Ok((definitions, instances))
    }

    /// Word keeps the definitions in the order of their signed identifiers,
    /// so a new one takes an identifier above all others.
    fn next_id(&mut self, even: bool) -> Result<u32> {
        let top = (self.definitions.iter())
            .map(|record| record.list_id() as i32)
            .max()
            .unwrap_or(0)
            .max(0) as u32;
        let free = |id: &u32| !self.used.contains(id) && (!even || id.is_multiple_of(2));
        let id = (top + 1..=i32::MAX as u32)
            .find(free)
            .or_else(|| (1..top).find(free))
            .ok_or_else(corrupted)?;
        self.used.insert(id);
        Ok(id)
    }

    /// Append a definition under a new identifier and return its index.
    pub(crate) fn push_definition(&mut self, mut record: ListRecord) -> Result<usize> {
        let index = self.definitions.len();
        if index >= MAX_DEFINITIONS {
            return Err(corrupted());
        }
        let id = self.next_id(false)?;
        // An even template code stands for a user-defined format.
        let template = self.next_id(true)?;
        record.head[..4].copy_from_slice(&id.to_le_bytes());
        record.head[4..8].copy_from_slice(&template.to_le_bytes());
        self.definitions.push(record);
        self.names
            .get_or_insert_default()
            .resize(index + 1, String::new());
        Ok(index)
    }

    /// Append an instance and return its index.
    pub(crate) fn push_instance(
        &mut self,
        definition: usize,
        starts: &[(u8, u16)],
    ) -> Result<usize> {
        let index = self.instances.len();
        let id = self.unique(definition).ok_or_else(corrupted)?;
        if index >= MAX_INSTANCES || starts.len() > 9 {
            return Err(corrupted());
        }
        let mut head = [0; 16];
        head[..4].copy_from_slice(&id.to_le_bytes());
        head[12] = starts.len() as u8;
        let mut data = u32::MAX.to_le_bytes().to_vec();
        for &(level, start) in starts {
            data.extend(u32::from(start).to_le_bytes());
            data.extend((u32::from(level) | 0x10).to_le_bytes());
        }
        self.instances.push(InstanceRecord { head, data });
        Ok(index)
    }

    /// The identifier of a definition, unless an earlier one has it too.
    pub(crate) fn unique(&self, definition: usize) -> Option<u32> {
        let id = self.definitions.get(definition)?.list_id();
        (self.position(id) == Some(definition)).then_some(id)
    }

    pub(crate) fn position(&self, list_id: u32) -> Option<usize> {
        self.definitions.iter().position(|d| d.list_id() == list_id)
    }
}

impl InstanceRecord {
    pub(crate) fn list_id(&self) -> u32 {
        u32::from_le_bytes([self.head[0], self.head[1], self.head[2], self.head[3]])
    }
}

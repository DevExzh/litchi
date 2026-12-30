//! Edit list definitions and instances. The records that an edit does not
//! name keep their bytes.

use super::definition::{Fonts, replace};
use super::{CharacterValue, Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::numbering::{
    ListAlignment, ListFollowCharacter, ListRecord, ListRecords, NumberFormat, default_bullet,
    level_template,
};

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);
const LEVEL_HEAD: usize = 28;

/// Changes to one level of a list definition. Absent fields retain their
/// stored values.
#[derive(Debug, Default)]
pub struct ListLevelUpdate<'a> {
    /// First number, at most 32767.
    pub start: Option<u16>,
    /// Number format. A change to bullets alone also takes a bullet
    /// character when the level has none.
    pub format: Option<NumberFormat>,
    /// Number text. `%1` through `%9` stand for the numbers of the levels.
    pub text: Option<&'a str>,
    /// Alignment of the number.
    pub alignment: Option<ListAlignment>,
    /// What separates the number from the text.
    pub follow: Option<ListFollowCharacter>,
    /// The number restarts only after one of the first levels, as many as
    /// given here. It never restarts for zero.
    pub restart: Option<u8>,
    /// Show the numbers of the levels above in decimal.
    pub legal: Option<bool>,
    /// Left indent in twips.
    pub indent: Option<i16>,
    /// Hanging indent in twips.
    pub hanging: Option<i16>,
    /// Formatting of the number, with fonts already registered.
    pub character: Vec<CharacterValue<'a>>,
}

/// A list definition that is being changed or created.
#[derive(Clone, PartialEq, Eq)]
pub struct ListDefinition(ListRecord);

impl ListDefinition {
    /// Nine levels that show decimal numbers, letters and Roman numerals in
    /// turn, or different bullets.
    #[must_use]
    pub fn new(bullet: bool) -> Self {
        let mut record = ListRecord::template(bullet, false);
        record.set_hybrid(true);
        Self(record)
    }

    /// Change the kind of list. A list with one level gains the others from
    /// the template.
    ///
    /// # Errors
    /// Refuses to drop the deeper levels of an existing definition, which
    /// paragraphs and styles can use.
    pub fn set_kind(&mut self, simple: bool, hybrid: bool) -> Result<()> {
        let stored = !self.0.head.starts_with(&[0; 8]);
        if stored && simple && !self.0.simple() {
            return Err(INVALID);
        }
        if simple != self.0.simple() {
            let bullet = self.0.levels[0].get(4) == Some(&(NumberFormat::Bullet as u8));
            self.0.set_simple(simple, bullet);
        }
        if hybrid != self.0.hybrid() {
            self.0.set_hybrid(hybrid);
        }
        Ok(())
    }

    /// Replace a level by a plain decimal one without indents.
    ///
    /// # Errors
    /// Refuses a level that the definition does not have.
    pub fn reset_level(&mut self, level: u8) -> Result<()> {
        let record = self.0.levels.get_mut(usize::from(level)).ok_or(INVALID)?;
        *record = level_template(level, false, false);
        record[4] = NumberFormat::Arabic as u8;
        Ok(())
    }
}

/// Current list tables during a set of consecutive edits. Only the finished
/// tables are appended to the document.
pub struct ListEdits<'a> {
    /// The document, unless the edits only check what a document accepts.
    edit: Option<&'a mut Edit>,
    records: ListRecords,
    fonts: Fonts,
    changes: usize,
    // Positions at the time of each removal. New records always append.
    removed_instances: Vec<usize>,
    removed_definitions: Vec<usize>,
    property: Option<&'static str>,
}

impl Edit {
    pub(crate) fn lists(&mut self) -> Result<ListEdits<'_>> {
        Ok(ListEdits {
            records: (self.editor.list_records())
                .map_err(|_error| Error::Refused(Refusal::ParagraphLayoutDependency))?,
            fonts: Fonts::new(self)?,
            edit: Some(self),
            changes: 0,
            removed_instances: Vec::new(),
            removed_definitions: Vec::new(),
            property: None,
        })
    }
}

impl ListEdits<'_> {
    /// Edits of a document without lists, which nothing stores. They show
    /// what a new document accepts.
    ///
    /// # Errors
    /// Returns an error if the empty tables cannot be read.
    pub fn detached() -> Result<Self> {
        Ok(Self {
            edit: None,
            records: ListRecords::parse(&[], &[], &[], None).map_err(Error::Invalid)?,
            fonts: Fonts::detached(),
            changes: 0,
            removed_instances: Vec::new(),
            removed_definitions: Vec::new(),
            property: None,
        })
    }

    /// Number of list definitions, earlier changes included.
    #[must_use]
    pub fn definitions(&self) -> usize {
        self.records.definitions.len()
    }

    /// Number of list instances, earlier changes included.
    #[must_use]
    pub fn instances(&self) -> usize {
        self.records.instances.len()
    }

    /// A copy of a definition to change.
    #[must_use]
    pub fn definition(&self, index: usize) -> Option<ListDefinition> {
        self.records
            .definitions
            .get(index)
            .cloned()
            .map(ListDefinition)
    }

    /// The first number of a level, if the definition has the level.
    #[must_use]
    pub fn start(&self, definition: usize, level: u8) -> Option<u32> {
        let levels = &self.records.definitions.get(definition)?.levels;
        let start = levels.get(usize::from(level))?.first_chunk::<4>()?;
        Some(u32::from_le_bytes(*start))
    }

    /// The field responsible for the last refused level update, if known.
    #[must_use]
    pub fn property(&self) -> Option<&'static str> {
        self.property
    }

    /// Register a font for use by a later update of a level.
    ///
    /// # Errors
    /// Refuses a name a font table cannot hold and a full or missing table.
    pub fn register_font(&mut self, name: &str) -> Result<bool> {
        self.fonts.register(name)
    }

    /// Change one level of `definition`, which is not stored yet.
    ///
    /// # Errors
    /// Refuses a missing level, number text the level cannot store and
    /// formatting outside its range.
    pub fn update_level(
        &mut self,
        definition: &mut ListDefinition,
        level: u8,
        change: &ListLevelUpdate<'_>,
    ) -> Result<()> {
        self.property = None;
        let slot = definition.0.levels.get_mut(usize::from(level));
        let record = slot.ok_or(INVALID)?;
        let changed = self.level(record, level, change)?;
        if changed != *record {
            *record = changed;
            // The level no longer is the one Word proposed.
            record[5] &= !0x80;
        }
        Ok(())
    }

    fn level(&mut self, record: &[u8], level: u8, change: &ListLevelUpdate<'_>) -> Result<Vec<u8>> {
        let mut refuse = |key| {
            self.property = Some(key);
            INVALID
        };
        let (head, rest) = record.split_at_checked(LEVEL_HEAD).ok_or(INVALID)?;
        let mut head = head.to_vec();
        let (layout, rest) = (rest.split_at_checked(usize::from(head[25]))).ok_or(INVALID)?;
        let (format, text) = (rest.split_at_checked(usize::from(head[24]))).ok_or(INVALID)?;
        let mut layout = layout.to_vec();
        let mut format = format.to_vec();
        let mut text = (text.get(2..).ok_or(INVALID)?.as_chunks::<2>().0.iter())
            .map(|unit| u16::from_le_bytes(*unit))
            .collect::<Vec<_>>();
        if let Some(start) = change.start {
            if start > 0x7fff {
                return Err(refuse("start"));
            }
            head[..4].copy_from_slice(&u32::from(start).to_le_bytes());
        }
        if let Some(format) = change.format {
            // [MS-DOC] 2.9.150 excludes these from list levels.
            if matches!(format as u8, 0x08 | 0x09 | 0x0f | 0x13) {
                return Err(refuse("format"));
            }
            head[4] = format as u8;
        }
        let bullet = head[4] == NumberFormat::Bullet as u8;
        if let Some(value) = change.text {
            let (units, positions) = number_text(value, level).ok_or_else(|| refuse("text"))?;
            if units != text {
                head[6..15].copy_from_slice(&positions);
                text = units;
            }
        } else if bullet && change.format.is_some() && !one_character(&text) {
            head[6..15].fill(0);
            text = vec![default_bullet(level)];
        }
        // A bullet is a single character.
        if bullet && (change.text.is_some() || change.format.is_some()) && !one_character(&text) {
            return Err(refuse("text"));
        }
        if let Some(alignment) = change.alignment {
            head[5] = head[5] & !3 | alignment as u8;
        }
        if let Some(legal) = change.legal {
            head[5] = head[5] & !4 | u8::from(legal) << 2;
        }
        if let Some(restart) = change.restart {
            if restart > level {
                return Err(refuse("lvlRestart"));
            }
            // Word drops a nested level if fNoRestart is set with
            // ilvlRestartLim equal to the level itself. Clearing the flag
            // means every upper level restarts the counter.
            if restart == level && level != 0 {
                if head[5] & 8 != 0 {
                    head[5] &= !8;
                    head[26] = 0;
                }
            } else {
                head[5] |= 8;
                head[26] = restart;
            }
        }
        if let Some(follow) = change.follow {
            head[15] = follow as u8;
        }
        for (key, value) in [
            ("indent", change.indent.map(ParagraphValue::LeftIndent)),
            (
                "hanging",
                change
                    .hanging
                    .map(|v| ParagraphValue::FirstLineIndent(v.saturating_neg())),
            ),
        ] {
            let Some(value) = value else { continue };
            let (ops, fragment) = value
                .style_fragment(&layout)
                .map_err(|_error| refuse(key))?;
            replace(&mut layout, ops, &fragment, None)?;
            head[25] = u8::try_from(layout.len()).map_err(|_error| refuse(key))?;
        }
        for &value in &change.character {
            let property = value.property();
            let mut refuse = |_error| {
                self.property = Some(property.wire_name());
                INVALID
            };
            let fragment = (self.fonts.fragment(&format, value)).map_err(&mut refuse)?;
            if let Some(fragment) = fragment {
                replace(&mut format, property.opcodes(), &fragment, None).map_err(&mut refuse)?;
            }
            head[24] = u8::try_from(format.len()).map_err(|_error| refuse(INVALID))?;
        }
        let mut record = head;
        record.extend_from_slice(&layout);
        record.extend_from_slice(&format);
        // The count of units, which is at most 255 here or as stored.
        let count = u16::try_from(text.len()).map_err(|_error| INVALID)?;
        record.extend(count.to_le_bytes());
        for unit in text {
            record.extend(unit.to_le_bytes());
        }
        Ok(record)
    }

    /// Store a definition at `index`, or append it at the current count, and
    /// report whether anything changed. `name` replaces the list name.
    ///
    /// # Errors
    /// Refuses a name that is empty, too long or in use, and full tables.
    pub fn write_definition(
        &mut self,
        index: usize,
        definition: ListDefinition,
        name: Option<&str>,
    ) -> Result<bool> {
        self.property = None;
        if let Some(name) = name {
            let others = (self.records.names.iter().flatten().enumerate())
                .any(|(other, used)| other != index && used == name);
            if name.is_empty() || name.encode_utf16().count() > 255 || others {
                self.property = Some("name");
                return Err(INVALID);
            }
        }
        self.admit(1)?;
        let mut changed = false;
        if let Some(stored) = self.records.definitions.get_mut(index) {
            if *stored != definition.0 {
                *stored = definition.0;
                changed = true;
            }
        } else if index == self.records.definitions.len() {
            (self.records.push_definition(definition.0)).map_err(Error::Invalid)?;
            changed = true;
        } else {
            return Err(INVALID);
        }
        if let Some(name) = name {
            let count = self.records.definitions.len();
            let names = self.records.names.get_or_insert_default();
            names.resize(count, String::new());
            if names[index] != name {
                name.clone_into(&mut names[index]);
                changed = true;
            }
        }
        if changed {
            self.changes += 1;
            self.fonts.keep();
        }
        Ok(changed)
    }

    /// Append an instance of `definition` and return its index. An empty
    /// slice of starts continues the numbers of the definition.
    ///
    /// # Errors
    /// Refuses levels that the definition does not have, starts above 32767
    /// and a full table.
    pub fn add_instance(&mut self, definition: usize, starts: &[(u8, u16)]) -> Result<usize> {
        let valid = |&(level, start): &(u8, u16)| {
            start <= 0x7fff && self.start(definition, level).is_some()
        };
        if !starts.iter().all(valid) {
            return Err(INVALID);
        }
        self.admit(1)?;
        let index = (self.records.push_instance(definition, starts)).map_err(Error::Invalid)?;
        self.changes += 1;
        Ok(index)
    }

    /// Let an instance use another definition.
    ///
    /// # Errors
    /// Refuses a missing instance or definition, and a list with one level
    /// in place of one with nine, which could orphan deeper paragraphs.
    pub fn retarget(&mut self, instance: usize, definition: usize) -> Result<bool> {
        let id = self.records.unique(definition).ok_or(INVALID)?;
        let old = (self.records.instances.get(instance))
            .ok_or(INVALID)?
            .list_id();
        if old == id {
            return Ok(false);
        }
        let deep =
            (self.records.position(old)).is_some_and(|old| !self.records.definitions[old].simple());
        if deep && self.records.definitions[definition].simple() {
            return Err(INVALID);
        }
        self.admit(1)?;
        self.records.instances[instance].head[..4].copy_from_slice(&id.to_le_bytes());
        self.changes += 1;
        Ok(true)
    }

    /// Remove the instance at a zero-based position. Its paragraphs lose
    /// their numbering, and later instances retain their own paragraphs.
    ///
    /// # Errors
    /// Refuses an absent instance or an edit over the operation limit.
    pub fn remove_instance(&mut self, index: usize) -> Result<()> {
        if index >= self.instances() {
            return Err(INVALID);
        }
        self.admit(1)?;
        self.records.instances.remove(index);
        self.removed_instances.push(index);
        self.changes += 1;
        Ok(())
    }

    /// Remove the definition at a zero-based position and all its instances.
    ///
    /// # Errors
    /// Refuses an absent definition or an edit over the operation limit.
    pub fn remove_definition(&mut self, index: usize) -> Result<()> {
        if index >= self.definitions() {
            return Err(INVALID);
        }
        self.admit(1)?;
        // An instance names the first definition with the stored identifier.
        if let Some(id) = self.records.unique(index) {
            let mut kept = 0;
            self.records.instances.retain(|instance| {
                if instance.list_id() == id {
                    self.removed_instances.push(kept);
                    false
                } else {
                    kept += 1;
                    true
                }
            });
        }
        self.records.definitions.remove(index);
        if let Some(names) = &mut self.records.names
            && index < names.len()
        {
            names.remove(index);
        }
        self.removed_definitions.push(index);
        self.changes += 1;
        Ok(())
    }

    /// Check that the document accepts `operations` more changes.
    ///
    /// # Errors
    /// Refuses changes over the operation limit of the document.
    pub fn admit(&self, operations: usize) -> Result<()> {
        let Some(edit) = &self.edit else {
            return Ok(());
        };
        let fonts = usize::from(self.fonts.pending());
        let observed =
            edit.changes.len() + edit.auxiliary_operations + self.changes + fonts + operations;
        let limit = edit.source.transaction_limits.operations;
        if observed > limit {
            return Err(Error::Refused(Refusal::OperationLimit { observed, limit }));
        }
        Ok(())
    }

    /// Publish all changes as one set of list tables.
    ///
    /// # Errors
    /// Refuses a malformed or protected document.
    pub fn finish(self) -> Result<()> {
        if self.changes != 0
            && let Some(edit) = self.edit
        {
            self.fonts.publish(edit)?;
            edit.editor
                .publish_lists(
                    &self.records,
                    &self.removed_instances,
                    &self.removed_definitions,
                )
                .map_err(Error::Invalid)?;
            edit.auxiliary_changed = true;
            edit.auxiliary_operations += self.changes;
        }
        Ok(())
    }
}

fn one_character(text: &[u16]) -> bool {
    matches!(text, [unit] if *unit > 8)
}

// The stored text and the positions of its placeholders. [MS-DOC] 2.9.149
// allows the numbers of the level itself and of the levels above it, and no
// more placeholders than there are such levels.
fn number_text(text: &str, level: u8) -> Option<(Vec<u16>, [u8; 9])> {
    let mut units = Vec::new();
    let mut positions = [0; 9];
    let mut count = 0;
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        let placeholder = (chars.peek().filter(|_| c == '%'))
            .and_then(|next| "123456789".find(*next))
            .and_then(|above| u8::try_from(above).ok());
        if let Some(above) = placeholder {
            chars.next();
            if above > level || count > usize::from(level) {
                return None;
            }
            *positions.get_mut(count)? = u8::try_from(units.len() + 1).ok()?;
            count += 1;
            units.push(above.into());
        } else if c <= '\u{8}' {
            return None;
        } else {
            units.extend_from_slice(c.encode_utf16(&mut [0; 2]));
        }
    }
    (units.len() <= 255).then_some((units, positions))
}

#[cfg(test)]
mod tests {
    use super::number_text;

    #[test]
    fn number_text_places_only_available_levels() {
        let units = [40, 0, 46, 1, 41, 32, 49, 48, 48, 37].to_vec();
        assert_eq!(
            number_text("(%1.%2) 100%", 1),
            Some((units, [2, 4, 0, 0, 0, 0, 0, 0, 0]))
        );
        assert!(number_text("%2", 0).is_none());
        assert!(number_text("%1%1", 0).is_none());
        assert!(number_text("\u{3}", 8).is_none());
        assert!(number_text(&"x".repeat(256), 0).is_none());
    }
}

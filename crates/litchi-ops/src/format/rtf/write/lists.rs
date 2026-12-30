//! Resolve paragraph numbering against the original document and the lists
//! created by earlier additions to this body.

use super::{
    Commit, ParagraphProperties, Position, Result, Rtf, RunTables, SemanticLimits, appearance,
    bound, native_edit, publish_format,
};
use crate::{Code, Error, transaction::LimitKind, value::Scalar};
use litchi_rtf::edit::ParagraphAppearance;
use litchi_rtf::list::ListLevelType as Format;
use litchi_rtf::text::ParagraphFormat;
use std::collections::HashMap;

pub(in super::super) type Binding = (i32, u8);
type Level = (Format, i32, bool);

pub(in super::super) fn binding(p: ParagraphFormat<'_>) -> Option<Binding> {
    Some((
        p.list_override().filter(|n| *n > 0)?,
        p.list_level().unwrap_or(0),
    ))
}

#[derive(Clone, Default)]
pub(in super::super) struct Catalog(HashMap<i32, [Option<Level>; 9]>);

impl Rtf {
    fn catalog(&self) -> &Catalog {
        self.0.lists.get_or_init(|| {
            let definitions: HashMap<_, _> =
                self.0.package.lists().iter().map(|l| (l.id, l)).collect();
            let mut catalog = Catalog::default();
            for entry in self.0.package.list_overrides() {
                let mut levels = [None; 9];
                if let Some(list) = definitions.get(&entry.list_id) {
                    for level in &list.levels {
                        let start = entry
                            .levels
                            .iter()
                            .find(|l| l.level == level.level)
                            .and_then(|l| l.start_at)
                            .or(entry.start_at_override.filter(|_| level.level == 0))
                            .unwrap_or(level.start_at);
                        if let Some(slot) = levels.get_mut(usize::from(level.level)) {
                            // New overrides use an ordinary bullet or the level
                            // placeholder followed by a period and a tab.
                            let simple = match level.level_type {
                                litchi_rtf::ListLevelType::Bullet => level.number_text == "•",
                                litchi_rtf::ListLevelType::Decimal => {
                                    level.number_text.as_bytes() == [level.level, b'.']
                                },
                                _ => false,
                            } && level.picture_index.is_none()
                                && level.follow == litchi_rtf::ListFollow::Tab
                                && !level.include_previous
                                && !level.no_restart;
                            *slot = Some((level.level_type, start, simple));
                        }
                    }
                }
                catalog.0.insert(entry.index, levels);
            }
            catalog
        })
    }

    pub(in super::super) fn numbering(&self, p: ParagraphFormat<'_>) -> Option<Level> {
        let (id, level) = binding(p)?;
        self.catalog()
            .0
            .get(&id)?
            .get(usize::from(level))
            .copied()
            .flatten()
    }

    pub(crate) fn list_level(&self, p: ParagraphFormat<'_>) -> Option<(&'static str, i32, bool)> {
        let (format, start, simple) = self.numbering(p)?;
        Some((
            if format == Format::Bullet {
                "bullet"
            } else {
                "ordered"
            },
            start,
            simple,
        ))
    }
}

pub(super) fn requested(fields: &ParagraphProperties<'_>) -> bool {
    fields
        .appearance
        .iter()
        .any(|f| matches!(f.0, 11 | 12 | 31 | 32))
}

pub(super) fn requested_level(fields: &ParagraphProperties<'_>) -> u8 {
    fields
        .appearance
        .iter()
        .find(|f| f.0 == 12)
        .and_then(|f| f.2.to_string().parse::<u8>().ok())
        .unwrap_or(0)
}

/// An addition at a shallower level continues the previous outer list.
/// An unnumbered paragraph ends the search, even across more deeply nested items.
pub(super) fn previous(
    file: &Rtf,
    position: usize,
    fields: &ParagraphProperties<'_>,
) -> Option<Binding> {
    let level = requested_level(fields);
    let mut previous = None;
    for paragraph in file.package().body().paragraphs().take(position) {
        let current = binding(paragraph.format());
        if current.is_none_or(|b| b.1 <= level) {
            previous = current;
        }
    }
    previous
}

#[derive(Default)]
pub(super) struct Planner {
    added: HashMap<i32, [Option<Level>; 9]>,
}

impl Planner {
    pub(super) fn plan(
        &mut self,
        file: &Rtf,
        tables: &mut RunTables,
        fields: &ParagraphProperties<'_>,
        current: Option<Binding>,
        previous: Option<Binding>,
        patch: &mut ParagraphAppearance,
    ) -> Result<()> {
        let (mut id, mut level, mut style, mut start) = (None, None, None, None);
        let mut wire = "listStyle";
        let mut id_key = None;
        for &(i, key, value) in &fields.appearance {
            if !matches!(i, 11 | 12 | 31 | 32) {
                continue;
            }
            wire = key;
            let bad = || {
                Error::new(Code::InvalidValue, "invalid RTF list property")
                    .with_property_wire(key.to_owned())
            };
            if i == 31 {
                let text = value.as_text().ok_or_else(bad)?.trim();
                if text.is_empty() {
                    return Err(bad());
                }
                let is = |names: &[&str]| names.iter().any(|n| text.eq_ignore_ascii_case(n));
                style = Some(if is(&["none", "clear", "remove"]) {
                    None
                } else {
                    Some(is(&["bullet", "ul", "unordered"]))
                });
            } else {
                let n = value
                    .with_coerced(crate::value::ValueType::Int, |v| match v {
                        Some(Scalar::Int(n)) => {
                            i32::try_from(n).ok().filter(|n| *n >= 0).ok_or_else(bad)
                        },
                        _ => Err(bad()),
                    })
                    .map_err(|e| e.with_property_wire(key))?;
                match i {
                    11 => {
                        id = Some(n);
                        id_key = Some(key);
                    },
                    12 if n <= 8 => level = Some(n as u8),
                    32 => start = Some(n),
                    _ => return Err(bad()),
                }
            }
            if (id == Some(0) || style == Some(None))
                && (id.is_some_and(|n| n > 0)
                    || style.flatten().is_some()
                    || level.is_some()
                    || start.is_some())
            {
                return Err(appearance::unsupported(
                    key,
                    "removing a list conflicts with numbering properties",
                ));
            }
        }
        if id == Some(0) || style == Some(None) {
            patch.numbering = Some(None);
            return Ok(());
        }
        let explicit_level = level.is_some();
        let level = level.or(current.map(|c| c.1)).unwrap_or(0);
        let catalog = &file.catalog().0;
        let lookup = |id: &i32| self.added.get(id).or_else(|| catalog.get(id));
        let at = |id: i32| lookup(&id)?.get(usize::from(level)).copied().flatten();
        let matches = |n| {
            at(n).is_some_and(|(b, s, _)| {
                style.flatten().is_none_or(|v| v == (b == Format::Bullet))
                    && start.is_none_or(|v| v == s)
            })
        };
        if let Some(n) = id {
            if matches(n) {
                patch.use_level_indent = catalog.contains_key(&n);
                patch.numbering = Some(Some((n, level)));
                return Ok(());
            }
            if lookup(&n).is_some() || style.is_none() {
                return Err(appearance::unsupported(
                    id_key.unwrap_or(wire),
                    "the requested list must define this style, start and level",
                ));
            }
        } else {
            if let Some((n, _)) = current.filter(|c| matches(c.0)) {
                patch.use_level_indent = explicit_level && catalog.contains_key(&n);
                patch.numbering = Some(Some((n, level)));
                return Ok(());
            }
            if start.is_none()
                && let Some((n, _)) = previous.filter(|c| matches(c.0))
            {
                patch.numbering = Some(Some((n, level)));
                return Ok(());
            }
        }
        let bullet = style
            .flatten()
            .or_else(|| current.and_then(|c| at(c.0)).map(|l| l.0 == Format::Bullet))
            .unwrap_or(false);
        let wire = id_key.unwrap_or(wire);
        let n = match id {
            Some(n) => n,
            None => tables
                .next_list_override()
                .map_err(|e| appearance::refusal(e, wire))?,
        };
        let start = start.unwrap_or(1);
        tables
            .add_list(n, bullet, level, start)
            .map_err(|e| appearance::refusal(e, wire))?;
        let format = if bullet {
            Format::Bullet
        } else {
            Format::Decimal
        };
        let mut levels = [Some((format, 1, true)); 9];
        levels[usize::from(level)] = Some((format, start, true));
        self.added.insert(n, levels);
        patch.numbering = Some(Some((n, level)));
        Ok(())
    }
}

pub(super) fn set(
    file: &Rtf,
    positions: &[Position],
    fields: &ParagraphProperties<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let wire = fields
        .appearance
        .iter()
        .find(|f| matches!(f.0, 11 | 12 | 31 | 32))
        .map_or("listStyle", |f| f.1);
    if fields.text.is_some() {
        return Err(appearance::unsupported(
            wire,
            "set list properties separately from paragraph text",
        ));
    }
    bound(
        LimitKind::Operations,
        positions.len(),
        limits.max_operations(),
    )?;
    let mut batch = Batch::new(file, 0);
    for &pos in positions {
        batch.add(file, pos, fields, limits, None)?;
    }
    batch.commit(file, limits)
}

/// Distinct monotone paragraph paths can share a publication. Resolve
/// continuations in command order before visiting targets in source order.
pub(super) struct Batch {
    pub(super) first: usize,
    bindings: Vec<(Option<Binding>, litchi_rtf::Alignment)>,
    planner: Planner,
    tables: RunTables,
    positions: Vec<Position>,
    patches: Vec<ParagraphAppearance>,
    reserved: Option<usize>,
    origins: Vec<(Option<usize>, Box<str>)>,
}

impl Batch {
    pub(super) fn new(file: &Rtf, first: usize) -> Self {
        Self {
            first,
            bindings: file
                .package()
                .body()
                .paragraphs()
                .map(|p| (binding(p.format()), p.format().alignment()))
                .collect(),
            planner: Planner::default(),
            tables: RunTables::new(file.package()),
            positions: Vec::new(),
            patches: Vec::new(),
            reserved: None,
            origins: Vec::new(),
        }
    }

    pub(super) fn accepts(&mut self, position: Position, limits: &SemanticLimits) -> bool {
        if self.positions.len() >= limits.max_expanded_targets() {
            return false;
        }
        // A staging failure publishes the accepted prefix before retrying
        // this command. Never allocate the retried list in both snapshots.
        if !self.positions.is_empty() {
            let reserved = *self
                .reserved
                .get_or_insert_with(|| self.tables.staged_bytes_with_list().unwrap_or(usize::MAX));
            if reserved
                .saturating_add((self.positions.len() + 1) * size_of::<ParagraphAppearance>())
                > limits.max_staged_bytes()
            {
                return false;
            }
        }
        match self.positions.as_slice() {
            [] => true,
            [p] => *p != position,
            [first, .., last] if first < last => *last < position,
            [.., last] => *last > position,
        }
    }

    pub(super) fn add(
        &mut self,
        file: &Rtf,
        position: Position,
        fields: &ParagraphProperties<'_>,
        limits: &SemanticLimits,
        item: Option<usize>,
    ) -> Result<bool> {
        let index = position.get();
        let previous = index
            .checked_sub(1)
            .and_then(|i| self.bindings.get(i))
            .and_then(|b| b.0);
        let (current, alignment) = self
            .bindings
            .get_mut(index)
            .ok_or_else(|| Error::new(Code::PathNotFound, "RTF paragraph does not exist"))?;
        let mut patch = appearance::parse(file, fields, &mut self.tables)?;
        let prior = self.tables.staged_bytes();
        self.planner.plan(
            file,
            &mut self.tables,
            fields,
            *current,
            previous,
            &mut patch,
        )?;
        bound(
            LimitKind::StagedBytes,
            (self.positions.len() + 1)
                .saturating_mul(size_of::<ParagraphAppearance>())
                .saturating_add(self.tables.staged_bytes()),
            limits.max_staged_bytes(),
        )?;
        if self.tables.staged_bytes() != prior {
            self.reserved = None;
        }
        self.origins.push((
            item,
            Box::from(
                fields
                    .appearance
                    .iter()
                    .find(|f| matches!(f.0, 11 | 12 | 31 | 32))
                    .map_or("listStyle", |f| f.1),
            ),
        ));
        let changed = patch.numbering.flatten() != *current
            || patch.alignment.is_some_and(|a| a != *alignment);
        *current = patch.numbering.flatten();
        self.positions.push(position);
        self.patches.push(patch);
        Ok(changed)
    }

    pub(super) fn commit(mut self, file: &Rtf, limits: &SemanticLimits) -> Result<Commit> {
        if self.positions.first() > self.positions.last() {
            self.positions.reverse();
            self.patches.reverse();
            self.origins.reverse();
        }
        let native = self
            .tables
            .commit(native_edit(file, limits)?, |edit| {
                edit.commit_paragraph_appearances(&self.positions, &self.patches)
            })
            .map_err(|e| {
                let (index, cause) = match e {
                    litchi_rtf::edit::Error::Update { index, source } => (index, *source),
                    _ => (0, e),
                };
                let Some((item, key)) = self.origins.get(index) else {
                    return Error::from(cause);
                };
                let error = appearance::refusal(cause, key);
                if let Some(n) = item {
                    error.with_item(*n)
                } else {
                    error
                }
            })?;
        publish_format(file, native, limits)
    }
}

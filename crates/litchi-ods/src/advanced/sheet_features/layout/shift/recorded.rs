//! Calc numbers the sheets in tracked positions starting at zero. A copy
//! inserts a sheet but does not duplicate the source's history.

use super::{Action, Change, Grid, Origin, Result, Splice, database, put, sf};
use crate::advanced::{TABLE, attribute_field, children, invalid_error, resolved_attribute};

impl Grid<'_> {
    pub(in crate::advanced) fn sheet_plan(
        &self,
        change: Change<'_>,
        destination: Option<usize>,
    ) -> Result<Vec<Splice>> {
        let mut edits = self.plan(change)?;
        // A move relocates whole source fragments. Only the history
        // outside the sheets needs new XML.
        if matches!(change, Change::Reorder) {
            edits.clear();
        }
        if !self.xml.contains("tracked-changes") {
            return Ok(edits);
        }
        let spans = self.spans;
        let parent = spans[self.table]
            .parent
            .ok_or_else(|| invalid_error("missing spreadsheet"))?;
        let tabs = children(spans, parent, TABLE, "table");
        let index =
            |n: usize| u32::try_from(n).map_err(|_| invalid_error("invalid ODS sheet position"));
        let from = index(tabs.partition_point(|&i| i < self.table))?;
        let action = match (change, destination) {
            (Change::Copy(_), Some(to)) => Some(Action::Insert(index(to)?)),
            (Change::Reorder, Some(to)) => Some(Action::Move {
                from,
                to: index(to)?,
            }),
            (Change::Drop, None) => Some(Action::Remove(from)),
            _ => None,
        };
        for owner in children(spans, parent, TABLE, "tracked-changes") {
            for (i, s) in sf::drawing::descendants(spans, owner) {
                if s.namespace.as_deref() != Some(TABLE) {
                    continue;
                }
                let raw = &self.xml[s.start..s.tag_end];
                let mut tag = None;
                let field = |local| resolved_attribute(self.xml, spans, i, TABLE, local);
                let blocked = || {
                    invalid_error(format!(
                        "Cannot edit sheet '{}': a recorded change ({}) would lose its sheet. Accept or reject the change first",
                        self.sheet, s.local
                    ))
                };
                let mut offset = None;
                for (key, value) in sf::tag_parts(raw)?.1 {
                    let Some((_, local)) = key.split_once(':') else {
                        continue;
                    };
                    if !matches!(
                        local,
                        "table"
                            | "start-table"
                            | "end-table"
                            | "position"
                            | "cell-address"
                            | "formula"
                    ) || attribute_field(self.xml, spans, i, TABLE, local, true)?.as_ref()
                        != Some(&key)
                    {
                        continue;
                    }
                    let new = match local {
                        "cell-address" | "formula" => {
                            if !matches!(change, Change::Rename(_) | Change::Drop) {
                                continue;
                            }
                            if local == "formula" {
                                self.formula(&value, change, Origin::default())?
                            } else {
                                self.addresses(&value, change, Origin::default(), false)?
                            }
                        },
                        _ => {
                            let Some(action) = action else { continue };
                            if local == "position" && field("type")?.as_deref() != Some("table") {
                                continue;
                            }
                            let at = value.parse::<u32>().map_err(|_| blocked())?;
                            // The insertion after the last tab is a boundary,
                            // not an index into the existing sheets.
                            let append = local == "position" && s.local == "insertion";
                            let new = action
                                .point(at)
                                .filter(|_| (at as usize) < tabs.len() + usize::from(append))
                                .ok_or_else(blocked)?;
                            // Preserve the entire interval of a movement. Inserting
                            // a sheet in its middle would include unrelated cells.
                            if matches!(local, "start-table" | "end-table") {
                                let delta = i64::from(new) - i64::from(at);
                                if offset.replace(delta).is_some_and(|d| d != delta) {
                                    return Err(blocked());
                                }
                            }
                            if local == "position" {
                                let count = field("count")?
                                    .as_deref()
                                    .unwrap_or("1")
                                    .parse::<u32>()
                                    .map_err(|_| blocked())?;
                                let last = at
                                    .checked_add(count.checked_sub(1).ok_or_else(blocked)?)
                                    .ok_or_else(blocked)?;
                                if last as usize >= tabs.len() + usize::from(append)
                                    || action.point(last) != new.checked_add(count - 1)
                                    || (s.local == "deletion" && at != new)
                                {
                                    return Err(blocked());
                                }
                            }
                            if at == new {
                                continue;
                            }
                            new.to_string()
                        },
                    };
                    if new != value {
                        tag = Some(database::replace(
                            tag.as_deref().unwrap_or(raw),
                            &key,
                            &new,
                        )?);
                    }
                }
                if let Some(tag) = tag {
                    put(&mut edits, s.start..s.tag_end, tag);
                }
            }
        }
        sf::sort_edits(&mut edits);
        Ok(edits)
    }
}

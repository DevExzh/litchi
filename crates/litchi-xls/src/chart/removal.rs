//! Invalidate only the links that lost their source when a tab was removed.
//! Charts have their own copies of values, labels and linked text. Their
//! SIIndex records select the role, and the cache column selects the series.

use super::wire::{
    BLANK, BOF, BRAI, EOF, EXTERN_SHEET, LABEL, LBL, NUMBER, SERIES, SERIES_TEXT, SI_INDEX, record,
    short_text, u16_at,
};
use super::{Cache, CacheKind, Role, Source, Value, codec, package};
use crate::formula::ShiftFormula;
use crate::{Error, Result};
use litchi_biff::{Limits, Records};
use litchi_core::edit::RefusalKind;

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "remove sheet",
        "a chart cache cannot be matched to its source. Remove the sheet in Excel",
    )
}

pub(crate) struct RemovedSources<'a> {
    deleted: &'a [usize],
    internal: &'a [u16],
    names: Option<Names>,
}

struct Names {
    local: Vec<bool>,
    lost: Vec<bool>,
    unresolved: Vec<bool>,
}

fn scan(tokens: &[u8]) -> Option<ShiftFormula> {
    ShiftFormula::scan(tokens, true, None, &|_, _| false, &|_, _| None)
}

impl<'a> RemovedSources<'a> {
    pub(crate) fn new(deleted: &'a [usize], internal: &'a [u16]) -> Self {
        Self {
            deleted,
            internal,
            names: None,
        }
    }

    fn direct(&self, formula: &ShiftFormula) -> bool {
        formula.three.iter().any(|r| {
            self.deleted
                .binary_search(&usize::from(r.extern_sheet))
                .is_ok()
        })
    }

    // Resolve PtgName and local PtgNameX against the already remapped Lbl
    // slots. Walk the name graph once, including forward references and cycles.
    fn affected_names(&self, globals: &[u8]) -> Result<Names> {
        let mut local = Vec::new();
        let mut labels = vec![&[][..]];
        for item in Records::new(globals, Limits::default())? {
            let rec = item?;
            let p = rec.payload();
            match rec.kind().get() {
                EOF => break,
                LBL => labels.push(p),
                EXTERN_SHEET => {
                    for entry in p[2..].chunks_exact(6) {
                        local.push(self.internal.contains(&u16_at(entry, 0)?));
                    }
                },
                _ => {},
            }
        }
        let mut dependents = vec![Vec::new(); labels.len()];
        let mut pending = Vec::new();
        let mut unknown = Vec::new();
        for (index, p) in labels.iter().enumerate().skip(1) {
            let Some(&flags) = p.get(14) else {
                unknown.push(index);
                continue;
            };
            let start = 15 + usize::from(p[3]) * (1 + usize::from(flags & 1));
            let Some(formula) = p
                .get(start..start + usize::from(u16_at(p, 4)?))
                .and_then(scan)
            else {
                unknown.push(index);
                continue;
            };
            if self.direct(&formula) {
                pending.push(index);
            }
            for (_, xti, slot) in formula.names {
                if xti.is_none_or(|i| local.get(usize::from(i)) == Some(&true))
                    && let Some(readers) = dependents.get_mut(slot as usize)
                {
                    readers.push(index);
                }
            }
        }
        let propagate = |mut queue: Vec<usize>| {
            let mut affected = vec![false; labels.len()];
            while let Some(index) = queue.pop() {
                if !std::mem::replace(&mut affected[index], true) {
                    queue.extend_from_slice(&dependents[index]);
                }
            }
            affected
        };
        Ok(Names {
            local,
            lost: propagate(pending),
            unresolved: propagate(unknown),
        })
    }

    fn lost(&mut self, tokens: &[u8], globals: &[u8]) -> Result<bool> {
        let Some(formula) = scan(tokens) else {
            return Err(unsupported());
        };
        if self.direct(&formula) {
            return Ok(true);
        }
        if formula.names.is_empty() {
            return Ok(false);
        }
        if self.names.is_none() {
            self.names = Some(self.affected_names(globals)?);
        }
        let names = self.names.as_ref().ok_or_else(unsupported)?;
        for (_, xti, n) in formula.names {
            if let Some(i) = xti
                && !*names.local.get(usize::from(i)).ok_or_else(unsupported)?
            {
                continue;
            }
            if *names.lost.get(n as usize).ok_or_else(unsupported)? {
                return Ok(true);
            }
            if names.unresolved[n as usize] {
                return Err(unsupported());
            }
        }
        Ok(false)
    }

    pub(crate) fn append(&mut self, out: &mut Vec<u8>, sheet: &[u8]) -> Result<()> {
        if self.deleted.is_empty() {
            out.extend_from_slice(sheet);
            return Ok(());
        }
        let mut stack = Vec::new();
        let mut copied = 0;
        for item in Records::new(sheet, Limits::default())? {
            let rec = item?;
            let kind = rec.kind().get();
            let p = rec.payload();
            match kind {
                BOF => stack.push(package::is_chart_bof(p).then(Chart::default)),
                EOF => {
                    stack.pop();
                    if stack.is_empty() {
                        break;
                    }
                },
                _ => {},
            }
            let Some(Some(chart)) = stack.last_mut() else {
                continue;
            };
            out.extend_from_slice(&sheet[copied..rec.offset()]);
            copied = rec.offset() + rec.encoded().len();
            if !chart.replace(kind, p, self, out)? {
                out.extend_from_slice(rec.encoded());
            }
        }
        out.extend_from_slice(&sheet[copied..]);
        Ok(())
    }
}

#[derive(Default)]
struct Chart {
    series: Vec<Series>,
    cache: Option<CacheKind>,
    text: bool,
    changed: bool,
}

#[derive(Default)]
struct Series {
    at: usize,
    lost: [bool; 4],
    written: [bool; 4],
}

impl Chart {
    fn replace(
        &mut self,
        kind: u16,
        p: &[u8],
        sources: &mut RemovedSources<'_>,
        out: &mut Vec<u8>,
    ) -> Result<bool> {
        let text = std::mem::take(&mut self.text);
        match kind {
            SERIES => {
                if p.len() != 12 {
                    return Err(unsupported());
                }
                self.series.push(Series {
                    at: out.len() + 4,
                    ..Series::default()
                });
            },
            BRAI if p.get(1) == Some(&(Source::Cells as u8)) => {
                let tokens = p
                    .get(8..8 + usize::from(u16_at(p, 6)?))
                    .ok_or_else(unsupported)?;
                if tokens.is_empty() || !sources.lost(tokens, out)? {
                    return Ok(false);
                }
                if p[0] == Role::Name as u8 {
                    self.text = true;
                } else {
                    let s = self.series.last_mut().ok_or_else(unsupported)?;
                    let role = usize::from(p[0]);
                    *s.lost.get_mut(role).ok_or_else(unsupported)? = true;
                    let offset = match p[0] {
                        1 => 6,
                        2 => {
                            out[s.at..s.at + 2].copy_from_slice(&1u16.to_le_bytes());
                            4
                        },
                        3 => 10,
                        _ => return Err(unsupported()),
                    };
                    out[s.at + offset..s.at + offset + 2].copy_from_slice(&1u16.to_le_bytes());
                    self.changed = true;
                }
            },
            BRAI if p.starts_with(&[Role::Categories as u8, Source::Automatic as u8]) => {
                if let Some(s) = self.series.last_mut()
                    && s.lost[Role::Values as usize]
                {
                    out[s.at + 4..s.at + 6].copy_from_slice(&1u16.to_le_bytes());
                }
            },
            SERIES_TEXT if text => {
                out.extend(record(SERIES_TEXT, &short_text("#REF!")?)?);
                return Ok(true);
            },
            0x0200 if self.changed && p.len() >= 8 => {
                let mut height = 1;
                for s in &self.series {
                    for offset in [4, 6, 10] {
                        height = height.max(u16_at(out, s.at + offset)?);
                    }
                }
                let mut dims = p.to_vec();
                dims[4..8].copy_from_slice(&u32::from(height).to_le_bytes());
                out.extend(record(kind, &dims)?);
                return Ok(true);
            },
            SI_INDEX if self.changed => self.cache = CacheKind::from_wire(u16_at(p, 0)?),
            NUMBER | LABEL | BLANK | 0x0205 if self.changed => {
                let cache = self.cache.ok_or_else(unsupported)?;
                let column = u16_at(p, 2)?;
                let s = self
                    .series
                    .get_mut(usize::from(column))
                    .ok_or_else(unsupported)?;
                let role = cache.role() as usize;
                if s.lost[role] {
                    if !std::mem::replace(&mut s.written[role], true) {
                        let one = Cache::new(
                            cache,
                            u8::try_from(column).map_err(|_| unsupported())?,
                            0,
                            0,
                            Value::Number(1.0),
                        )?;
                        let (id, data) = codec::write_cache(&one)?;
                        out.extend(record(id, &data)?);
                    }
                    return Ok(true);
                }
            },
            _ => {},
        }
        Ok(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_link_to_a_local_name_does_not_invalidate_the_same_external_slot() {
        let mut globals = record(
            EXTERN_SHEET,
            &[2, 0, 0, 0, 255, 255, 255, 255, 1, 0, 0, 0, 0, 0],
        )
        .unwrap();
        let mut label = vec![0; 15];
        label[4] = 7;
        label.extend_from_slice(&[0x3a, 0, 0, 0, 0, 0, 0]);
        globals.extend(record(LBL, &label).unwrap());
        globals.extend(record(EOF, &[]).unwrap());
        let mut links = RemovedSources::new(&[0], &[0]);
        assert!(links.lost(&[0x23, 1, 0, 0, 0], &globals).unwrap());
        assert!(!links.lost(&[0x39, 1, 0, 1, 0, 0, 0], &globals).unwrap());
    }
}

//! Remove sheet-local names with their owner, except for names still
//! reachable from surviving formulas. Excel promotes these to workbook scope.

use super::{Error, LBL, RefusalKind, Result, Tab, binary, raw_records_until_eof};
use crate::cell_values::structural::name_refs;
use crate::sheet_features::edit::defined_name;
use std::borrow::Cow;
use std::collections::BTreeMap;

fn uncertain() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "remove sheet",
        "a formula may use a local name that cannot be remapped. Remove the sheet in Excel",
    )
}

/// Index zero stands for all references outside names. Lbl slots start at one.
pub(super) fn detach(
    workbook: &mut Cow<'_, [u8]>,
    tabs: &[Tab],
    position: usize,
) -> Result<Vec<bool>> {
    let tab = tabs
        .get(position)
        .ok_or_else(|| Error::WorksheetNotFound("removed tab position".into()))?;
    let records = raw_records_until_eof(workbook)?;
    let mut local = vec![false];
    for record in records.iter().filter(|r| r.kind == LBL) {
        let scope = binary::read_u16_le_at(record.payload(workbook)?, 8)?;
        local.push(usize::from(scope) == position + 1);
    }
    if !local.contains(&true) {
        return Ok(Vec::new());
    }

    // Only follow references from retained records. Cycles wholly within
    // the deleted sheet disappear, as do names read only by its cells.
    let mut links = vec![Vec::new(); local.len()];
    if name_refs::visit(workbook, tab.start..tab.end, &mut |owner, n, at| {
        let Some(refs) = links.get_mut(owner) else {
            return true;
        };
        refs.push((n as usize, at));
        false
    }) != Some(false)
    {
        return Err(uncertain());
    }

    let labels: Vec<_> = records.iter().filter(|r| r.kind == LBL).collect();
    let mut globals = BTreeMap::new();
    for (i, label) in labels.iter().enumerate() {
        let p = label.payload(workbook)?;
        if binary::read_u16_le_at(p, 8)? == 0 && p[0] & 0x20 == 0 {
            let key = defined_name(p).ok_or_else(uncertain)?.to_lowercase();
            if globals.insert(key, i + 1).is_some() {
                return Err(uncertain());
            }
        }
    }

    let mut omit = local.clone();
    let mut binding: Vec<_> = (0..local.len()).collect();
    let mut roots: Vec<_> = (0..local.len()).filter(|&i| !local[i]).collect();
    while let Some(from) = roots.pop() {
        for &(to, _) in &links[from] {
            if to == 0 || to >= omit.len() {
                return Err(uncertain());
            }
            if omit[to] && binding[to] == to {
                let p = labels[to - 1].payload(workbook)?;
                if p[0] & 0x2e != 0 {
                    return Err(uncertain());
                }
                let key = defined_name(p).ok_or_else(uncertain)?.to_lowercase();
                if let Some(&global) = globals.get(&key) {
                    // Excel binds the surviving reader to the workbook
                    // definition when it already owns this spelling.
                    binding[to] = global;
                } else {
                    omit[to] = false;
                    roots.push(to);
                }
            }
        }
    }

    let mut next = 0_u32;
    let mut slots = vec![0; local.len()];
    for slot in 1..slots.len() {
        if !omit[slot] {
            next += 1;
            slots[slot] = next;
        }
    }

    // The ordinal is four bytes in both PtgName and PtgNameX. Edit it at
    // the source offset before the directory and sheet streams relocate.
    for (i, refs) in links.iter().enumerate() {
        if !omit[i] {
            for &(n, at) in refs {
                let mapped = slots[binding[n]];
                if mapped as usize != n {
                    let start = at.ok_or_else(uncertain)?;
                    workbook.to_mut()[start..start + 4].copy_from_slice(&mapped.to_le_bytes());
                }
            }
        }
    }
    Ok(omit)
}

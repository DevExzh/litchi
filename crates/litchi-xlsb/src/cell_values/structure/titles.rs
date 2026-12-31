//! Excel lists worksheet titles before chart titles, regardless of tab order.

use super::{Kind, Result, catalog::title_error};
use crate::sheet::Tab;
use litchi_ooxml_common::xml::sheet_name;
use std::borrow::Cow;

pub(super) struct Titles<'a> {
    pub(super) xml: Cow<'a, [u8]>,
    pub(super) names: Vec<&'a str>,
    // Source catalog position to title slot. Empty for a single catalog.
    slots: Vec<usize>,
    worksheets: usize,
}

impl<'a> Titles<'a> {
    pub(super) fn from_tabs(xml: &'a [u8], tabs: &[Tab<'a>]) -> Result<Self> {
        let count = tabs.len();
        let charts = tabs.iter().filter(|tab| tab.kind() == Kind::Chart).count();
        let worksheets = count - charts;
        let groups = if charts == 0 {
            None
        } else {
            sheet_name::chart_title_groups(xml, worksheets, charts).map_err(title_error)?
        };
        let Some(xml) = groups else {
            return Ok(Self {
                xml: Cow::Borrowed(xml),
                names: tabs.iter().map(Tab::name).collect(),
                slots: Vec::new(),
                worksheets: count,
            });
        };
        let mut titles = vec![""; count];
        let mut slots = Vec::with_capacity(count);
        let mut next = [0, worksheets];
        for tab in tabs {
            let slot = &mut next[usize::from(tab.kind() == Kind::Chart)];
            slots.push(*slot);
            titles[*slot] = tab.name();
            *slot += 1;
        }
        Ok(Self {
            xml,
            names: titles,
            slots,
            worksheets,
        })
    }

    /// A rename only needs to match the existing title text. Leave alternate
    /// content to the reference scanner, which checks the affected names
    /// individually. Only try a grouped catalog when tab order didn't match.
    pub(super) fn rename(
        xml: &'a [u8],
        tabs: &[Tab<'a>],
        renames: &[sheet_name::Rename<'_>],
    ) -> Result<Option<Vec<u8>>> {
        let names = tabs.iter().map(Tab::name).collect::<Vec<_>>();
        let result = sheet_name::rewrite(xml, renames, &names, super::excel_name_eq);
        if matches!(
            result,
            Err(sheet_name::Error::Blocked(
                sheet_name::BlockReason::UnmodeledReference
            ))
        ) && tabs.iter().any(|tab| tab.kind() == Kind::Chart)
        {
            let grouped = Self::from_tabs(xml, tabs)?;
            if !grouped.slots.is_empty() {
                return Ok(sheet_name::rewrite(
                    xml,
                    renames,
                    &grouped.names,
                    super::excel_name_eq,
                )?);
            }
        }
        Ok(result?)
    }

    pub(super) fn insertion(&self, position: usize) -> usize {
        if self.slots.is_empty() {
            return position;
        }
        self.slots[..position]
            .iter()
            .filter(|&&slot| slot < self.worksheets)
            .count()
    }

    // Both a permutation and a sorted selection retain relative order
    // within each of the two groups.
    pub(super) fn positions<'b>(&self, positions: &'b [usize]) -> Cow<'b, [usize]> {
        if self.slots.is_empty() {
            return Cow::Borrowed(positions);
        }
        let slots = positions.iter().map(|&position| self.slots[position]);
        Cow::Owned(
            slots
                .clone()
                .filter(|&i| i < self.worksheets)
                .chain(slots.filter(|&i| i >= self.worksheets))
                .collect(),
        )
    }
}

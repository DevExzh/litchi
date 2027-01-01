//! Resolve the table through its enclosing groups. Refit only the ancestors
//! whose bounds changed, using the same transforms as other group members.
use super::{
    DrawingChange, Result, TableShape, Target, Transaction, finish_group, format_at,
    selected_table, unsupported, wire,
};
use crate::shapes::{GroupTransform, shape_enum::GroupShape};
use crate::slide_order::{connector, records::Replacement, stacking};

/// Slide master units per unit of the coordinates that hold a table, for x and y.
/// PowerPoint counts in EMUs inside a group. Row minimum heights and the
/// alternate drawing always use the size on the slide.
pub(in crate::slide_order) type Scale = [f64; 2];

pub(in crate::slide_order) fn scale(map: GroupTransform) -> Scale {
    let [_, _, x, y] = map.project([0., 0., 1., 1.], 0);
    [x, y]
}

pub(super) fn scaled(n: i32, scale: f64) -> i32 {
    (f64::from(n) * scale).round().max(f64::from(n.min(1))) as i32
}

pub(super) struct Site<'a> {
    pub table: &'a TableShape,
    pub parents: Vec<&'a GroupShape<'static>>,
    pub scale: Scale,
}

impl<'a> Site<'a> {
    pub(super) fn locate(
        slide: &'a crate::Slide<'_>,
        target: Target,
        members: &[usize],
    ) -> Result<Self> {
        let table = stacking::selected(slide, target, members)?
            .as_table()
            .ok_or_else(unsupported)?;
        let mut parents = Vec::new();
        let mut map = GroupTransform::IDENTITY;
        if let Some((_, outer)) = members.split_last() {
            let mut path = vec![target.shape().get()];
            path.extend_from_slice(outer);
            map = GroupTransform::walk(slide.shapes()?, &path, Some(&mut parents))
                .ok_or_else(unsupported)?;
        }
        Ok(Self {
            table,
            parents,
            scale: scale(map),
        })
    }

    pub(super) fn select<'b>(&self, mut group: &'b [u8]) -> Result<&'b [u8]> {
        for parent in &self.parents {
            group = selected_table(group, parent.id())?;
        }
        selected_table(group, self.table.id())
    }

    pub(super) fn finish(&self, out: &mut Vec<u8>, owners: [&[u8]; 5]) -> Result<()> {
        if self.parents.is_empty() {
            return finish_group(out, owners).map(drop);
        }
        let [slide, _, _, _, old] = owners;
        let start = old.as_ptr() as usize - slide.as_ptr() as usize;
        let table = &mut out[start..];
        let len = u32::try_from(table.len() - wire::HEADER_LEN).map_err(|_| unsupported())?;
        table[4..8].copy_from_slice(&len.to_le_bytes());
        *out = connector::replace_table(slide, &self.parents, table)?;
        Ok(())
    }
}

pub(in crate::slide_order) fn is_size(c: &DrawingChange) -> bool {
    use DrawingChange::*;
    matches!(
        c,
        ResizeRow(..) | ResizeColumn(..) | ColumnWidths(_) | RowHeight(_)
    )
}

impl Transaction {
    pub(in crate::slide_order) fn size_member_table(
        &mut self,
        target: Target,
        members: &[usize],
        changes: &[DrawingChange],
    ) -> Result<()> {
        let (reader, at) = self.located(target.slide())?;
        let slide = reader.slide_at(at)?.ok_or_else(unsupported)?;
        let site = Site::locate(&slide, target, members)?;
        let sizes: Vec<_> = changes.iter().filter(|c| is_size(c)).cloned().collect();
        self.stage_records(Some(target.slide()), false, |view| {
            let old = view.slide.ok_or_else(unsupported)?.bytes;
            let updated = format_at(old, &site, None, &sizes, &mut |_, _| Err(unsupported()))?;
            Ok(Replacement {
                slide: (updated != old).then_some(updated),
                document: None,
            })
        })
        .map(drop)
    }
}

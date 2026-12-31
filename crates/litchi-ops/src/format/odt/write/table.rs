//! Translation of table dimensions and borders to OpenDocument properties.

use super::{
    Coerced, Edit, Kind, LeafKind, LeafNode, LimitKind, Result, SemanticLimits, bool_of, bound,
    color_of, length_text_of, odf_length, required, text_error, text_of, wrong,
};
use crate::format::odf_table;
use crate::value::LengthContext;
use litchi_odt::body::TableProperty as P;

#[derive(Default)]
pub(super) struct Update {
    pub(super) direct: Vec<(P, String)>,
    grid: [Option<String>; 8],
}

impl Update {
    #[inline(never)]
    pub(super) fn push(
        &mut self,
        kind: Kind,
        index: usize,
        key: &'static str,
        value: Option<Coerced>,
    ) -> Result<()> {
        if kind == Kind::Table && index >= 8 {
            self.grid[index - 8] = Some(if index == 8 {
                length_text_of(value, key)?
            } else {
                odf_table::border(&required(text_of(value, key)?, key)?)
                    .ok_or_else(|| wrong(key))?
            });
            return Ok(());
        }
        let mut property = super::spec::table_key(kind, index).ok_or_else(|| wrong(key))?;
        let v = match property {
            P::Fill => match &value {
                Some(Coerced::Color(color))
                    if matches!(color.base(),super::Base::Rgb(rgb) if rgb.alpha()==0)
                        && color.transforms().is_empty() =>
                {
                    "transparent".to_owned()
                },
                _ => color_of(value, key)?.to_hex_string(),
            },
            P::KeepTogether => if bool_of(value, key)? {
                "always"
            } else {
                "auto"
            }
            .to_owned(),
            P::Header => bool_of(value, key)?.to_string(),
            _ => match required(value, key)? {
                Coerced::Length(length) => odf_length(length),
                Coerced::Text(text) => match property {
                    P::VerticalAlign if text == "center" => "middle".to_owned(),
                    P::VerticalAlign
                        if !matches!(text.as_str(), "top" | "middle" | "bottom" | "automatic") =>
                    {
                        return Err(wrong(key));
                    },
                    P::Align | P::VerticalAlign => text,
                    P::Width if text.ends_with('%') => {
                        property = P::RelativeWidth;
                        text
                    },
                    P::Width | P::ColumnWidths => {
                        odf_table::widths(&text, LengthContext::WordSpacing, odf_length)
                            .ok_or_else(|| wrong(key))?
                    },
                    _ => odf_table::border(&text).ok_or_else(|| wrong(key))?,
                },
                _ => return Err(wrong(key)),
            },
        };
        if self.direct.iter().any(|(k, _)| {
            *k == property
                || matches!(
                    (*k, property),
                    (P::Height, P::ExactHeight) | (P::ExactHeight, P::Height)
                )
        }) {
            return Err(wrong(key));
        }
        if matches!(property, P::Border | P::Padding) {
            self.direct.insert(0, (property, v));
        } else {
            self.direct.push((property, v));
        }
        Ok(())
    }

    pub(super) fn bytes(&self) -> usize {
        size_of::<Self>()
            + self.direct.iter().map(|(_, v)| v.len()).sum::<usize>()
            + self.grid.iter().flatten().map(String::len).sum::<usize>()
    }

    pub(super) fn stage(&self, edit: &mut Edit, id: litchi_odt::body::NodeId) -> Result<()> {
        if !self.direct.is_empty() {
            edit.set_table_properties(id, &self.direct)
                .map_err(text_error)?;
        }
        Ok(())
    }

    pub(super) fn has_grid(&self) -> bool {
        self.grid.iter().any(Option::is_some)
    }

    // ODF has no table-wide padding or border. Apply each edge to the
    // adjacent cell styles, stopping at the outer table's own rows.
    #[cold]
    pub(super) fn cells(
        &self,
        table: LeafNode<'_>,
        edit: &mut Edit,
        ops: &mut usize,
        bytes: &mut usize,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let rows = table.children().filter(|r| r.kind() == LeafKind::Row);
        let mut rows = rows.peekable();
        let mut first = true;
        while let Some(row) = rows.next() {
            let mut left = true;
            let mut cells = row
                .children()
                .filter(|c| matches!(c.kind(), LeafKind::Cell | LeafKind::CoveredCell))
                .peekable();
            while let Some(cell) = cells.next() {
                if cell.kind() == LeafKind::CoveredCell
                    || (self.grid[2..].iter().any(Option::is_some)
                        && cell
                            .attribute(super::Attribute::ColumnsRepeated)
                            .is_some_and(|n| n != "1"))
                {
                    return Err(super::refusal(
                        super::Code::UnsupportedCapability,
                        "individual table edges require unmerged, unrepeated ODT cells",
                    ));
                }
                let mut changes = Vec::new();
                for (k, i) in [
                    (P::Padding, 0),
                    (P::Border, 1),
                    (P::BorderTop, if first { 2 } else { 6 }),
                    (P::BorderBottom, if rows.peek().is_none() { 3 } else { 6 }),
                    (P::BorderLeft, if left { 4 } else { 7 }),
                    (P::BorderRight, if cells.peek().is_none() { 5 } else { 7 }),
                ] {
                    if let Some(v) = &self.grid[i] {
                        changes.push((k, v.clone()));
                    }
                }
                left = false;
                if changes.is_empty() {
                    continue;
                }
                *ops += 1;
                *bytes += changes
                    .iter()
                    .map(|(_, v)| size_of::<(P, String)>() + v.len())
                    .sum::<usize>();
                bound(LimitKind::Operations, *ops, limits.max_operations())?;
                bound(LimitKind::StagedBytes, *bytes, limits.max_staged_bytes())?;
                edit.set_table_properties(cell.id(), &changes)
                    .map_err(text_error)?;
            }
            first = false;
        }
        Ok(())
    }
}

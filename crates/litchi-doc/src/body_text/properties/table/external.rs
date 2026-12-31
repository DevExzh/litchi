//! The two views of a Word row mark ([MS-DOC] 2.4.3, 2.6.2 and 2.9.210).

use super::{
    COMPLEX, CellProperties, Error, INVALID, Refusal, Result, Storage, StyleSheet, TableValue,
    format_copy, op, overlaps, papx_body_without, put, records_of,
};
use crate::parts::pap_bin_table::SPRM_P_TABLE_PROPS_LEGACY;
use crate::tracked_revision::{RevisionEditor, StoryText};

pub(super) const EXTERNAL: Error = Error::Refused(Refusal::ExternalTableProperties);
const PRC_SIZE: std::ops::RangeInclusive<usize> = 10..=crate::writer::fkp::MAX_PRC_DATA_GRPPRL;

impl Storage {
    pub(super) fn layout_error(self) -> Error {
        match self {
            Self::Inline => COMPLEX,
            Self::Data | Self::Compatibility => EXTERNAL,
        }
    }

    pub(super) fn parse_error(self, error: crate::package::Error) -> Error {
        match self {
            Self::Inline => Error::Invalid(error),
            Self::Data | Self::Compatibility => EXTERNAL,
        }
    }
}

pub(super) fn row_mark(editor: &RevisionEditor, mark: u32) -> Result<&[u8]> {
    if let Some(body) = editor.row_mark_properties(mark).map_err(Error::Invalid)? {
        return Ok(body);
    }
    // An unreadable PrcData can end the projected row at the last cell.
    // Inspect the following delimiter for diagnostics only.
    if let Some(next) = editor
        .row_mark_properties(mark + 1)
        .map_err(Error::Invalid)?
    {
        let body = papx_body_without(next.get(2..).ok_or(COMPLEX)?, &[])?;
        if records_of(&body)?.iter().any(|s| {
            matches!(
                s.opcode,
                op::SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY | op::SPRM_P_HUGE_PAPX
            )
        }) {
            return Err(EXTERNAL);
        }
    }
    Err(COMPLEX)
}

pub(in crate::body_text::properties) fn referenced(
    data: &[u8],
    offset: Option<u32>,
) -> Result<Vec<u8>> {
    let bytes = data
        .get(offset.ok_or(EXTERNAL)? as usize..)
        .ok_or(EXTERNAL)?;
    let [lo, hi, rest @ ..] = bytes else {
        return Err(EXTERNAL);
    };
    let size = usize::from(u16::from_le_bytes([*lo, *hi]));
    if !PRC_SIZE.contains(&size) {
        return Err(EXTERNAL);
    }
    let body = rest.get(..size).ok_or(EXTERNAL)?;
    records_of(body).map_err(|_error| EXTERNAL)?;
    Ok(body.to_vec())
}

// Never edit a referenced list in place. Other row marks, including marks
// outside this story, can still point at the original bytes.
pub(in crate::body_text::properties) struct Data<'a> {
    pub(in crate::body_text::properties) source: &'a [u8],
    pub(in crate::body_text::properties) appended: Vec<u8>,
}

impl Data<'_> {
    pub(in crate::body_text::properties) fn append(&mut self, body: &[u8]) -> Result<[u8; 4]> {
        let offset = self
            .source
            .len()
            .checked_add(self.appended.len())
            .and_then(|offset| u32::try_from(offset).ok())
            .ok_or(EXTERNAL)?;
        let size = u16::try_from(body.len()).map_err(|_error| EXTERNAL)?;
        if !PRC_SIZE.contains(&body.len()) || offset.checked_add(2 + u32::from(size)).is_none() {
            return Err(EXTERNAL);
        }
        self.appended.extend(size.to_le_bytes());
        self.appended.extend_from_slice(body);
        Ok(offset.to_le_bytes())
    }
}

pub(super) struct RowProperties {
    primary: Vec<u8>,
    // Original list and position of the sprmPTableProps operand.
    compatibility: Option<(Vec<u8>, usize)>,
    huge: bool,
}

// Word starts a new table when adjacent rows disagree on positioning,
// direction or style. Preserve the grid, direct formatting and unknown
// records of the incoming row. The style must precede direct overrides.
fn table_setting(code: u16) -> bool {
    use op::*;
    matches!(
        code,
        SPRM_T_ISTD
            | SPRM_T_JC
            | SPRM_T_JC90
            | SPRM_T_DXA_LEFT
            | SPRM_T_WIDTH_INDENT
            | SPRM_T_TLP
            | SPRM_T_F_BI_DI
            | SPRM_T_F_BI_DI90
            | SPRM_T_PC
            | SPRM_T_DXA_ABS
            | SPRM_T_DYA_ABS
            | SPRM_T_DXA_FROM_TEXT
            | SPRM_T_DYA_FROM_TEXT
            | SPRM_T_DXA_FROM_TEXT_RIGHT
            | SPRM_T_DYA_FROM_TEXT_BOTTOM
            | SPRM_T_F_NO_ALLOW_OVERLAP
            | SPRM_T_F_CANT_OVERLAP
            | SPRM_P_PC
            | SPRM_P_DXA_ABS
            | SPRM_P_DYA_ABS
            | SPRM_P_DXA_WIDTH
            | SPRM_P_W_HEIGHT_ABS
            | SPRM_P_WR
            | SPRM_P_DXA_FROM_TEXT10
            | SPRM_P_DXA_FROM_TEXT
            | SPRM_P_DYA_FROM_TEXT
            | SPRM_P_F_NO_ALLOW_OVERLAP
    )
}

fn settings(body: &[u8]) -> Result<Vec<u8>> {
    let mut out = Vec::new();
    for r in records_of(body)?.iter().filter(|r| table_setting(r.opcode)) {
        out.extend_from_slice(&body[r.offset..r.offset + r.size]);
    }
    Ok(out)
}

fn inherit(body: &mut Vec<u8>, target: &[u8]) -> Result<bool> {
    if settings(body)? == target {
        return Ok(false);
    }
    let mut out = Vec::with_capacity(body.len() + target.len());
    let mut first = true;
    for r in records_of(body)?.iter() {
        if first && (r.opcode >> 10) & 7 == 5 {
            out.extend_from_slice(target);
            first = false;
        }
        if !table_setting(r.opcode) {
            out.extend_from_slice(&body[r.offset..r.offset + r.size]);
        }
    }
    if first {
        out.extend_from_slice(target);
    }
    *body = out;
    Ok(true)
}

fn property_list(before: &[u8], data: &[u8]) -> Result<(Vec<u8>, bool)> {
    let mut body = papx_body_without(before.get(2..).ok_or(COMPLEX)?, &[])?;
    let huge = body.starts_with(&op::SPRM_P_HUGE_PAPX.to_le_bytes());
    if huge {
        if before[..2] != [0, 0] || body.len() != 6 {
            return Err(EXTERNAL);
        }
        let pointer = records_of(&body)?.iter().next().ok_or(EXTERNAL)?;
        body = referenced(data, pointer.operand_dword())?;
    }
    Ok((body, huge))
}

fn layout(style: &[u8], list: Vec<u8>, huge: bool, data: &mut Data<'_>) -> Result<Vec<u8>> {
    let mut layout = style.to_vec();
    let overflow = layout == [0, 0] && list.len() + 2 > super::super::MAX_PAPX_BYTES;
    layout.extend(RowProperties::store(huge || overflow, data, list)?);
    if layout.len() > super::super::MAX_PAPX_BYTES {
        return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
    }
    Ok(layout)
}

// The same indentation can also be stored directly in the grid. Shift
// every edge by the same distance, keeping the incoming column widths.
fn inherit_row(body: &mut Vec<u8>, target: &[u8]) -> Result<bool> {
    let mut changed = inherit(body, &settings(target)?)?;
    let origin = |bytes: &[u8]| -> Result<Option<(i16, std::ops::Range<usize>)>> {
        let records = records_of(bytes)?;
        let Some(def) = records.iter().find(|r| r.opcode == op::SPRM_T_DEF_TABLE) else {
            return Ok(None);
        };
        let grid = &bytes[def.offset + 4..def.offset + def.size];
        match grid {
            [count, lo, hi, rest @ ..] if rest.len() >= usize::from(*count) * 2 => Ok(Some((
                i16::from_le_bytes([*lo, *hi]),
                def.offset..def.offset + def.size,
            ))),
            _ => Err(COMPLEX),
        }
    };
    if let (Some((old, definition)), Some((new, _))) = (origin(body)?, origin(target)?)
        && old != new
    {
        // Width overrides outside TDefTable stay relative to this grid.
        super::grid_layout(&mut body[definition], 0, &[], Some(new))?;
        changed = true;
    }
    Ok(changed)
}

pub(super) fn place_row(
    editor: &mut RevisionEditor,
    text: &mut StoryText,
    source: u32,
    target: u32,
) -> Result<()> {
    let before = row_mark(editor, source)?;
    let mut data = Data {
        source: editor.data(),
        appended: Vec::new(),
    };
    let mut row = RowProperties::read(before, data.source)?;
    let dest = RowProperties::read(row_mark(editor, target)?, data.source)?;
    let mut changed = inherit_row(&mut row.primary, &dest.primary)?;
    if let Some((inline, at)) = &mut row.compatibility {
        let old = dest
            .compatibility
            .as_ref()
            .map_or(&dest.primary, |(list, _)| list);
        if changed {
            inline[*at..*at + 4].copy_from_slice(&data.append(&row.primary)?);
        }
        changed |= inherit_row(inline, old)?;
    }
    // Word repeats the floating frame on every direct cell paragraph.
    // A stale frame alone splits off the incoming row even when both
    // copies of its table properties now agree with the destination.
    let cell = editor
        .paragraph_grpprl(target.checked_sub(1).ok_or(COMPLEX)?)
        .map_err(Error::Invalid)?;
    let frame = settings(&property_list(&cell, data.source)?.0)?;
    for paragraph in text.cell_layouts_mut() {
        let (mut body, huge) = property_list(paragraph, data.source)?;
        if records_of(&body)?.iter().any(|r| {
            r.opcode == op::SPRM_P_ITAP && r.operand_dword().is_some_and(|depth| depth > 1)
        }) {
            continue;
        }
        if inherit(&mut body, &frame)? {
            *paragraph = layout(&paragraph[..2], body, huge, &mut data)?;
        }
    }
    if !changed && data.appended.is_empty() {
        return Ok(());
    }
    let layout = if changed {
        let list = row.compatibility.map_or(row.primary, |(list, _)| list);
        layout(&before[..2], list, row.huge, &mut data)?
    } else {
        before.to_vec()
    };
    editor
        .install_row_layout(text, layout, &data.appended)
        .map_err(Error::Invalid)
}

fn check_mark(prefix: &[u8], body: &[u8]) -> Result<()> {
    let (mut table, mut end) = (false, false);
    for s in records_of(prefix)?.iter().chain(records_of(body)?.iter()) {
        match s.opcode {
            op::SPRM_P_F_IN_TABLE => table = s.operand_byte() == Some(1),
            op::SPRM_P_F_TTP => end = s.operand_byte() == Some(1),
            _ => {},
        }
    }
    if !table || !end {
        return Err(EXTERNAL);
    }
    Ok(())
}

impl RowProperties {
    pub(super) fn read(before: &[u8], data: &[u8]) -> Result<Self> {
        let (mut body, huge) = property_list(before, data)?;
        if huge {
            check_mark(&[], &body)?;
        }
        let mut compatibility = None;
        let records = records_of(&body)?;
        let pointer = records
            .iter()
            .find(|s| matches!(s.opcode, op::SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY));
        if let Some(pointer) = pointer {
            // Anything before the pointer applies to both views. Keep the
            // shared paragraph prefix untouched and require independent TAPs.
            let prefix = &body[..pointer.offset];
            if records_of(prefix)?
                .iter()
                .any(|s| (s.opcode >> 10) & 7 == 5)
                || records.iter().any(|s| {
                    s.offset != pointer.offset
                        && matches!(s.opcode, op::SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY)
                })
            {
                return Err(EXTERNAL);
            }
            let primary = referenced(data, pointer.operand_dword())?;
            if records_of(&primary)?.iter().any(|s| {
                matches!(
                    s.opcode,
                    op::SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY | op::SPRM_P_HUGE_PAPX
                )
            }) {
                return Err(EXTERNAL);
            }
            check_mark(prefix, &primary)?;
            let at = pointer.offset + 2;
            compatibility = Some((body, at));
            body = primary;
        }
        Ok(Self {
            primary: body,
            compatibility,
            huge,
        })
    }

    pub(super) fn resize(
        self,
        data: &mut Data<'_>,
        change: &super::resize::Resize,
        normal_style: bool,
    ) -> Result<Vec<u8>> {
        let mut body = change.apply(&self.primary)?;
        if let Some((old, at)) = self.compatibility {
            let mut inline = change.apply(&old)?;
            inline[at..at + 4].copy_from_slice(&data.append(&body)?);
            body = inline;
        }
        // sprmPHugePapx needs a zero style index on the inline mark.
        let overflow = normal_style && body.len() + 2 > super::super::MAX_PAPX_BYTES;
        Self::store(self.huge || overflow, data, body)
    }

    pub(super) fn uses_style(&self) -> Result<bool> {
        let styled = |body: &[u8]| -> Result<bool> {
            Ok(records_of(body)?
                .iter()
                .any(|s| s.opcode == op::SPRM_T_ISTD))
        };
        Ok(styled(&self.primary)?
            || match &self.compatibility {
                Some((body, _)) => styled(body)?,
                None => false,
            })
    }

    pub(super) fn format(
        self,
        data: &mut Data<'_>,
        column: Option<u8>,
        values: &[TableValue],
        expected: usize,
        sheet: Option<&StyleSheet>,
        resolved: Option<&CellProperties>,
    ) -> Result<Vec<u8>> {
        let indirect = self.huge || self.compatibility.is_some();
        if indirect
            && values
                .iter()
                .enumerate()
                .any(|(i, v)| values[..i].iter().any(|w| overlaps(v, w)))
        {
            return Err(INVALID);
        }
        // The modern view is the one reported by get. A no-op must not
        // normalize a different representation of the same value in Word 97.
        let style_change = self.compatibility.is_some()
            && super::compatibility::style_change(&self.primary, values, sheet)?;
        let mut formatted = format_copy(
            self.primary,
            column,
            values,
            expected,
            sheet,
            resolved,
            if indirect {
                Storage::Data
            } else {
                Storage::Inline
            },
        )?;
        if formatted.is_empty() {
            return Ok(formatted);
        }
        if let Some((inline, at)) = self.compatibility {
            let mut inline = format_copy(
                inline,
                column,
                values,
                expected,
                sheet,
                None,
                Storage::Compatibility,
            )?;
            super::compatibility::update(
                &mut inline,
                &formatted,
                column,
                values,
                sheet,
                style_change,
            )?;
            inline[at..at + 4].copy_from_slice(&data.append(&formatted)?);
            formatted = inline;
        }
        Self::store(self.huge, data, formatted)
    }

    fn store(huge: bool, data: &mut Data<'_>, mut formatted: Vec<u8>) -> Result<Vec<u8>> {
        if huge {
            let mut pointer = op::SPRM_P_HUGE_PAPX.to_le_bytes().to_vec();
            pointer.extend(data.append(&formatted)?);
            formatted = pointer;
        }
        Ok(formatted)
    }
}

// A sprmTInsert row has no TC80s. Set both the grid and the preferred
// width, retaining wider ranges that still govern neighbouring cells.
pub(super) fn widths(body: &mut Vec<u8>, first: u8, widths: &[i16]) -> Result<()> {
    for (cell, &w) in (first..).zip(widths) {
        if !(1..=31680).contains(&w) {
            return Err(INVALID);
        }
        let range = [cell, cell + 1];
        let [lo, hi] = w.to_le_bytes();
        put(body, op::SPRM_T_DXA_COL, &range, &[lo, hi])?;
        put(body, op::SPRM_T_CELL_WIDTH, &range, &[3, lo, hi])?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shifting_a_grid_preserves_direct_column_widths() -> Result<()> {
        let mut row = vec![0x08, 0xd6, 6, 0, 1, 0, 0, 100, 0, 0x23, 0x76, 0, 1, 120, 0];
        let target = [0x08, 0xd6, 6, 0, 1, 50, 0, 220, 0, 0x8a, 0x54, 2, 0];
        assert!(inherit_row(&mut row, &target)?);
        assert_eq!(
            row,
            [
                0x8a, 0x54, 2, 0, 0x08, 0xd6, 6, 0, 1, 50, 0, 150, 0, 0x23, 0x76, 0, 1, 120, 0
            ]
        );
        Ok(())
    }

    #[test]
    fn huge_row_keeps_both_unknown_records_and_repoints_each_list() -> Result<()> {
        let flags = [0x16, 0x24, 1, 0x17, 0x24, 1];
        let mut data = Data {
            source: &[],
            appended: Vec::new(),
        };
        let mut modern = flags.to_vec();
        modern.extend([0xff, 0x25, 7, 0x21, 0x76, 0, 1, 100, 0, 0xfe, 0x25, 9]);
        let mut old = op::SPRM_P_TABLE_PROPS.to_le_bytes().to_vec();
        old.extend(data.append(&modern)?);
        old.extend(flags);
        old.extend([0x08, 0xd6, 6, 0, 1, 0, 0, 100, 0]);
        let mut papx = vec![0, 0, 0x46, 0x66];
        papx.extend(data.append(&old)?);
        let before = data.appended;
        let mut data = Data {
            source: &before,
            appended: Vec::new(),
        };
        let row = RowProperties::read(&papx, &before)?;
        let edited = row.format(&mut data, None, &[TableValue::Header(true)], 1, None, None)?;
        let mut after = before.clone();
        after.extend(data.appended);
        papx[2..].copy_from_slice(&edited);
        let updated = RowProperties::read(&papx, &after)?;
        assert_eq!(updated.primary, [modern.as_slice(), &[4, 0x34, 1]].concat());
        let (inline, at) = updated.compatibility.ok_or(EXTERNAL)?;
        assert_eq!(
            &inline[at..at + 4],
            &u32::try_from(before.len())
                .map_err(|_error| EXTERNAL)?
                .to_le_bytes()
        );
        assert_eq!(&inline[at + 4..], [&old[at + 4..], &[4, 0x34, 1]].concat());
        assert!(RowProperties::read(&papx, &before).is_err());
        Ok(())
    }
}

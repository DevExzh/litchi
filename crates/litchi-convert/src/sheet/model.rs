//! The sheet converter's neutral model is owned by the XLSX authoring leaf.

pub(crate) use litchi_xlsx::authoring::model::*;

/// Carry only enabled overrides. An automatic page number has no literal
/// starting value, even if the producer stored one in the setup record.
pub(super) fn project_first_page(
    objects: &mut litchi_xlsx::authoring::ObjectParts,
    sheet: usize,
    number: Option<i32>,
    recorder: &mut crate::report::Recorder<'_>,
) -> crate::error::Result<()> {
    use crate::report::{Category, Location, Reason};
    let Some(value) = number else { return Ok(()) };
    if let Some(first) = litchi_sheet::print::PageNumber::new(value) {
        objects.set_first_page_number(sheet, first);
        Ok(())
    } else {
        recorder.dropped(
            Category::PrintSettings,
            Location::Sheet { sheet },
            Reason::UnreadableSource,
        )
    }
}

/// Picture fields need a print drawing that the writers cannot copy. Keep
/// the raw codes where possible. The XLSB writer rejects unlinked pictures,
/// so remove just those fields when writing an XLSB package.
pub(super) fn repeating_sections(
    header: Option<&str>,
    footer: Option<&str>,
    to_xlsb: bool,
    location: crate::report::Location,
    recorder: &mut crate::report::Recorder<'_>,
) -> crate::error::Result<(Option<String>, Option<String>)> {
    use crate::report::{Category, Reason};
    let mut pictures = false;
    let mut copy = |source: &str| {
        let mut text = String::with_capacity(source.len());
        let mut start = 0;
        for range in litchi_sheet::print::Settings::picture_fields(source) {
            pictures = true;
            if !to_xlsb {
                break;
            }
            text.push_str(&source[start..range.start]);
            start = range.end;
        }
        text.push_str(&source[start..]);
        (!text.is_empty()).then_some(text)
    };
    let header = header.and_then(&mut copy);
    let footer = footer.and_then(copy);
    if pictures {
        if header.is_some() || footer.is_some() {
            recorder.degraded(Category::HeadersFooters, location, Reason::NotYetSupported)?;
        } else {
            recorder.dropped(Category::HeadersFooters, location, Reason::NotYetSupported)?;
        }
    }
    Ok((header, footer))
}

/// Supplemental storage indexed by position in the row-major cell list.
#[derive(Default)]
pub(crate) struct SheetStorage {
    /// The first blank stays in the grid. Longer runs also record their last column.
    pub(crate) blanks: Vec<(usize, u32)>,
    /// Color scales, data bars and icon sets interleaved with classic rules
    /// by worksheet priority.
    pub(crate) visuals: Vec<litchi_xlsb::conditional_formatting::Formatting>,
    /// The priority of each source rule on a sheet with visual rules.
    pub(crate) priorities: Vec<u32>,
    /// Whether the reader reported what the model lacks of each differential
    /// format.
    pub(crate) styles_checked: bool,
    /// Already rendered scalar formulas for the XLSB compiler.
    pub(crate) binary_formulas: Vec<(usize, String)>,
    #[cfg(feature = "ods")]
    pub(crate) open_formulas: std::collections::HashMap<(u32, u32), String>,
}

impl SheetStorage {
    pub(crate) fn push(&mut self, cells: &mut Vec<Cell>, row: u32, column: u32, xf: u32) {
        if let Some(previous) = cells.last()
            && previous.row == row
            && previous.xf == xf
            && previous.formula.is_none()
            && previous.value == Value::Blank
        {
            let index = cells.len() - 1;
            if let Some((_, end)) = self.blanks.last_mut().filter(|(i, _)| *i == index) {
                if end.checked_add(1) == Some(column) {
                    *end = column;
                    return;
                }
            } else if previous.column.checked_add(1) == Some(column) {
                self.blanks.push((index, column));
                return;
            }
        }
        cells.push(Cell {
            row,
            column,
            xf,
            value: Value::Blank,
            formula: None,
        });
    }
}

pub(crate) fn spans<'a>(
    cells: &'a [Cell],
    runs: Option<&'a SheetStorage>,
) -> impl Iterator<Item = (&'a Cell, u32)> {
    let mut runs = runs
        .map_or(&[][..], |r| r.blanks.as_slice())
        .iter()
        .peekable();
    cells.iter().enumerate().map(move |(i, cell)| {
        let last = runs
            .next_if(|(at, _)| *at == i)
            .map_or(cell.column, |&(_, last)| last);
        (cell, last)
    })
}

/// Shows and places the notes of a sheet as their source boxes say.
pub(crate) fn place_notes(
    sheet: &mut Sheet,
    index: usize,
    boxes: Vec<litchi_xlsx::authoring::NoteBox>,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
) {
    let boxes: std::collections::HashMap<_, _> = boxes
        .into_iter()
        .map(|note| ((note.row, note.column), note))
        .collect();
    for comment in &mut sheet.comments {
        let Some(note) = boxes.get(&(comment.row, comment.column)) else {
            continue;
        };
        comment.visible = note.visible;
        if let Some(anchor) = note.anchor {
            objects.set_note_anchor(index, comment.row, comment.column, anchor);
        }
    }
}

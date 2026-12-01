//! Bounded BIFF8 worksheet-window record codec.

use super::model::{Pane, PaneType, Range, Selection, View, invalid};
use super::{PANE_RECORD_TYPE, SCL_RECORD_TYPE, SELECTION_RECORD_TYPE, WINDOW2_RECORD_TYPE};
use crate::error::Result;
use crate::leniency::WorksheetDefect;

const PLV_RECORD_TYPE: u16 = 0x088b;

pub(super) fn read_u8(data: &[u8], offset: usize, record_type: u16, field: &str) -> Result<u8> {
    data.get(offset)
        .copied()
        .ok_or_else(|| invalid(record_type, format!("truncated {field}")))
}

pub(super) fn read_u16(data: &[u8], offset: usize, record_type: u16, field: &str) -> Result<u16> {
    let end = offset
        .checked_add(2)
        .ok_or_else(|| invalid(record_type, format!("{field} offset overflows")))?;
    let bytes = data
        .get(offset..end)
        .ok_or_else(|| invalid(record_type, format!("truncated {field}")))?;
    let bytes: [u8; 2] = bytes
        .try_into()
        .map_err(|_error| invalid(record_type, format!("truncated {field}")))?;
    Ok(u16::from_le_bytes(bytes))
}

pub(super) fn parse_zoom_percent(value: u16, record_type: u16, name: &str) -> Result<Option<u16>> {
    if value == 0 {
        Ok(None)
    } else if (10..=400).contains(&value) {
        Ok(Some(value))
    } else {
        Err(invalid(
            record_type,
            format!("{name} must be zero or between 10 and 400"),
        ))
    }
}

/// One repaired deviation of a `WINDOW` production record, recorded by the
/// caller against the carrying record's byte offset.
///
/// A WINDOW2 zoom field outside `0` and `10..=400` reads as the default
/// zoom: `[MS-XLS]` 2.4.346 notes \<144\> and \<145\> say Excel truncates
/// both fields into a byte when saving, and the page-break zoom is undefined
/// while page-break preview has an SCL, so a reader cannot rely on the
/// range; LibreOffice and Apache POI read any value. The record bytes are
/// kept as written.
pub(crate) struct ViewDefect {
    pub(crate) defect: WorksheetDefect,
    /// The carrying record's offset as passed to
    /// [`ViewCollector::feed_record_at`].
    pub(crate) offset: u32,
    pub(crate) raw: u32,
}

/// Reads a WINDOW2 zoom field, keeping an out-of-range value as a defect.
fn window_zoom(value: u16, defects: &mut Vec<(WorksheetDefect, u32)>) -> Option<u16> {
    match parse_zoom_percent(value, WINDOW2_RECORD_TYPE, "zoom") {
        Ok(percent) => percent,
        Err(_) => {
            defects.push((WorksheetDefect::ZoomLevel, u32::from(value)));
            None
        },
    }
}

#[cfg(test)]
pub(super) fn parse_window2(data: &[u8]) -> Result<View> {
    parse_window2_reporting(data, &mut Vec::new())
}

/// Reads a WINDOW2 record, pushing each repaired deviation with its raw
/// value.
pub(super) fn parse_window2_reporting(
    data: &[u8],
    defects: &mut Vec<(WorksheetDefect, u32)>,
) -> Result<View> {
    // A worksheet WINDOW2 is 18 bytes; some producers write the 10-byte
    // chart-sheet form, without the zoom and trailing fields. LibreOffice
    // and POI read it, and the absent zooms are the default zoom.
    if !matches!(data.len(), 10 | 18) {
        return Err(invalid(
            WINDOW2_RECORD_TYPE,
            format!("WINDOW2 payload must be 18 bytes, found {}", data.len()),
        ));
    }
    // MS-XLS 2.4.346: reserved1 (the top four flag bits), reserved2 and
    // reserved3 "MUST be ignored"; the flags keep only defined bits.
    let flags = read_u16(data, 0, WINDOW2_RECORD_TYPE, "WINDOW2.flags")? & 0x0fff;
    let first_visible_row = read_u16(data, 2, WINDOW2_RECORD_TYPE, "WINDOW2.first_visible_row")?;
    let first_visible_column =
        read_u16(data, 4, WINDOW2_RECORD_TYPE, "WINDOW2.first_visible_column")?;
    let gridline_color_index =
        read_u16(data, 6, WINDOW2_RECORD_TYPE, "WINDOW2.gridline_color_index")?;
    if first_visible_column > 255 {
        return Err(invalid(
            WINDOW2_RECORD_TYPE,
            "WINDOW2 first visible column exceeds 255",
        ));
    }
    if flags & 0x0100 != 0 && flags & 0x0008 == 0 {
        return Err(invalid(
            WINDOW2_RECORD_TYPE,
            "WINDOW2 frozen-without-split requires frozen panes",
        ));
    }
    if flags & 0x0008 != 0 && (first_visible_row == u16::MAX || first_visible_column == 255) {
        return Err(invalid(
            WINDOW2_RECORD_TYPE,
            "WINDOW2 sentinel visible origins cannot be frozen",
        ));
    }
    let mut flags = flags;
    let mut gridline_color_index = gridline_color_index;
    let uses_default_color = flags & DEFAULT_GRIDLINE_COLOR != 0;
    if gridline_color_index > DEFAULT_GRIDLINE_ICV
        || (gridline_color_index == DEFAULT_GRIDLINE_ICV) != uses_default_color
    {
        defects.push((
            WorksheetDefect::GridlineColor,
            u32::from(gridline_color_index),
        ));
        flags |= DEFAULT_GRIDLINE_COLOR;
        gridline_color_index = DEFAULT_GRIDLINE_ICV;
    }

    Ok(View {
        flags,
        first_visible_row,
        first_visible_column: crate::utils::truncate_u16_to_u8(first_visible_column),
        gridline_color_index,
        page_break_zoom_percent: match data.len() {
            18 => window_zoom(
                read_u16(data, 10, WINDOW2_RECORD_TYPE, "WINDOW2.page_break_zoom")?,
                defects,
            ),
            _ => None,
        },
        normal_zoom_percent: match data.len() {
            18 => window_zoom(
                read_u16(data, 12, WINDOW2_RECORD_TYPE, "WINDOW2.normal_zoom")?,
                defects,
            ),
            _ => None,
        },
        zoom_fraction: None,
        pane: None,
        selections: Vec::new(),
    })
}

/// `fDefaultHdr`: the gridlines use the window's default color.
const DEFAULT_GRIDLINE_COLOR: u16 = 0x0020;
/// The `icvHdr` value that goes with `fDefaultHdr`.
const DEFAULT_GRIDLINE_ICV: u16 = 64;

pub(super) fn parse_scl(data: &[u8]) -> Result<(u16, u16)> {
    if data.len() != 4 {
        return Err(invalid(
            SCL_RECORD_TYPE,
            format!("SCL payload must be 4 bytes, found {}", data.len()),
        ));
    }
    let numerator = read_u16(data, 0, SCL_RECORD_TYPE, "SCL.numerator")?;
    let denominator = read_u16(data, 2, SCL_RECORD_TYPE, "SCL.denominator")?;
    if numerator == 0
        || denominator == 0
        || numerator > i16::MAX as u16
        || denominator > i16::MAX as u16
    {
        return Err(invalid(
            SCL_RECORD_TYPE,
            "SCL numerator and denominator must be signed positive integers",
        ));
    }
    let numerator = u32::from(numerator);
    let denominator = u32::from(denominator);
    if numerator * 10 < denominator || numerator > denominator * 4 {
        return Err(invalid(
            SCL_RECORD_TYPE,
            "SCL zoom fraction must be between 1/10 and 4",
        ));
    }
    Ok((
        crate::utils::truncate_u32_to_u16(numerator),
        crate::utils::truncate_u32_to_u16(denominator),
    ))
}

#[cfg(test)]
pub(super) fn parse_pane(data: &[u8], frozen: bool) -> Result<Pane> {
    parse_pane_reporting(data, frozen, &mut Vec::new())
}

/// Reads a PANE record, pushing each repaired deviation with its raw value.
pub(super) fn parse_pane_reporting(
    data: &[u8],
    frozen: bool,
    defects: &mut Vec<(WorksheetDefect, u32)>,
) -> Result<Pane> {
    if data.len() != 10 {
        return Err(invalid(
            PANE_RECORD_TYPE,
            format!("PANE payload must be 10 bytes, found {}", data.len()),
        ));
    }
    let horizontal_split = read_u16(data, 0, PANE_RECORD_TYPE, "PANE.horizontal_split")?;
    let vertical_split = read_u16(data, 2, PANE_RECORD_TYPE, "PANE.vertical_split")?;
    let mut right_pane_left_column =
        read_u16(data, 6, PANE_RECORD_TYPE, "PANE.right_pane_left_column")?;
    if (frozen && horizontal_split > 255)
        || (!frozen && (horizontal_split > 32767 || vertical_split > 32767))
    {
        return Err(invalid(
            PANE_RECORD_TYPE,
            "PANE split position is outside its mode-specific bounds",
        ));
    }
    if right_pane_left_column > 255 {
        // Producers store 16384 when there is no vertical split; without
        // one the right pane starts at column 0.
        defects.push((
            WorksheetDefect::PaneColumn,
            u32::from(right_pane_left_column),
        ));
        right_pane_left_column = if horizontal_split == 0 { 0 } else { 255 };
    }
    // The trailing reserved byte "MUST be ignored" (MS-XLS 2.4.189).
    Ok(Pane {
        horizontal_split,
        vertical_split,
        bottom_pane_top_row: read_u16(data, 4, PANE_RECORD_TYPE, "PANE.bottom_pane_top_row")?,
        right_pane_left_column: crate::utils::truncate_u16_to_u8(right_pane_left_column),
        active_pane: PaneType::parse(
            read_u8(data, 8, PANE_RECORD_TYPE, "PANE.active_pane")?,
            PANE_RECORD_TYPE,
        )?,
    })
}

pub(super) fn parse_selection(data: &[u8]) -> Result<Selection> {
    if data.len() < 9 {
        return Err(invalid(
            SELECTION_RECORD_TYPE,
            "SELECTION payload is shorter than 9 bytes",
        ));
    }
    let active_column = read_u16(data, 3, SELECTION_RECORD_TYPE, "SELECTION.active_column")?;
    let active_range_index = read_u16(
        data,
        5,
        SELECTION_RECORD_TYPE,
        "SELECTION.active_range_index",
    )?;
    let range_count = usize::from(read_u16(
        data,
        7,
        SELECTION_RECORD_TYPE,
        "SELECTION.range_count",
    )?);
    if active_column > 255 {
        return Err(invalid(
            SELECTION_RECORD_TYPE,
            "SELECTION active column exceeds 255",
        ));
    }
    if active_range_index & 0x8000 != 0 {
        return Err(invalid(
            SELECTION_RECORD_TYPE,
            "SELECTION active range index must be nonnegative",
        ));
    }
    // Ranges are read by count, as LibreOffice and POI read them; padding
    // some producers leave after the last range is ignored.
    if range_count > 1369 || data.len() < 9 + range_count * 6 {
        return Err(invalid(
            SELECTION_RECORD_TYPE,
            "SELECTION range count does not match its payload",
        ));
    }
    let mut ranges = Vec::with_capacity(range_count);
    let range_data = data
        .get(9..9 + range_count * 6)
        .ok_or_else(|| invalid(SELECTION_RECORD_TYPE, "truncated SELECTION ranges"))?;
    for chunk in range_data.as_chunks::<6>().0.iter() {
        let range = Range {
            first_row: read_u16(chunk, 0, SELECTION_RECORD_TYPE, "SELECTION.first_row")?,
            last_row: read_u16(chunk, 2, SELECTION_RECORD_TYPE, "SELECTION.last_row")?,
            first_column: read_u8(chunk, 4, SELECTION_RECORD_TYPE, "SELECTION.first_column")?,
            last_column: read_u8(chunk, 5, SELECTION_RECORD_TYPE, "SELECTION.last_column")?,
        };
        if range.first_row > range.last_row || range.first_column > range.last_column {
            return Err(invalid(
                SELECTION_RECORD_TYPE,
                "SELECTION contains an inverted range",
            ));
        }
        ranges.push(range);
    }
    Ok(Selection {
        pane: PaneType::parse(
            read_u8(data, 0, SELECTION_RECORD_TYPE, "SELECTION.pane")?,
            SELECTION_RECORD_TYPE,
        )?,
        active_row: read_u16(data, 1, SELECTION_RECORD_TYPE, "SELECTION.active_row")?,
        active_column: crate::utils::truncate_u16_to_u8(active_column),
        active_range_index,
        ranges,
    })
}

/// The last optional part read of one `WINDOW` production, which is
/// `Window2 [PLV] [Scl] [Pane] *Selection`.
///
/// ```text
/// Start --PLV--> PageLayout
/// Start | PageLayout --Scl--> Zoom
/// Start | PageLayout | Zoom --Pane--> Pane
/// any phase --Selection--> Selections
/// ```
///
/// A PLV, Scl or Pane that arrives in any other phase is out of order. Window2
/// and every record outside the production start over at `Start`.
#[derive(Clone, Copy)]
enum ViewPhase {
    Start,
    PageLayout,
    Zoom,
    Pane,
    Selections,
}

/// Collects only primary `WINDOW` productions, excluding custom-view selections.
pub(crate) struct ViewCollector {
    views: Vec<View>,
    current: Option<View>,
    phase: ViewPhase,
    /// Repaired deviations not yet taken by the caller.
    defects: Vec<ViewDefect>,
    /// Byte offset of the current view's WINDOW2 record.
    window_offset: u32,
    /// Byte offset of the current view's PANE record.
    pane_offset: u32,
}

impl ViewCollector {
    pub(crate) fn new() -> Self {
        Self {
            views: Vec::new(),
            current: None,
            phase: ViewPhase::Start,
            defects: Vec::new(),
            window_offset: 0,
            pane_offset: 0,
        }
    }

    fn push_defects(&mut self, offset: u32, found: Vec<(WorksheetDefect, u32)>) {
        self.defects
            .extend(found.into_iter().map(|(defect, raw)| ViewDefect {
                defect,
                offset,
                raw,
            }));
    }

    fn finish_current(&mut self) -> Result<()> {
        if let Some(mut view) = self.current.take() {
            let mut found = Vec::new();
            view.validate_selection_groups(&mut found)?;
            if view
                .pane
                .as_ref()
                .is_some_and(|pane| pane.horizontal_split == 0 && pane.vertical_split == 0)
            {
                // A Pane that splits neither axis describes no pane; it is
                // ignored, as LibreOffice ignores it.
                view.pane = None;
                self.push_defects(self.pane_offset, vec![(WorksheetDefect::PaneSplit, 0)]);
            }
            self.push_defects(self.window_offset, found);
            if let Some(pane) = view.pane.as_ref() {
                if !super::model::pane_exists(
                    pane.horizontal_split,
                    pane.vertical_split,
                    pane.active_pane,
                ) {
                    return Err(invalid(PANE_RECORD_TYPE, "PANE active pane does not exist"));
                }
                if view.selections.iter().any(|selection| {
                    !super::model::pane_exists(
                        pane.horizontal_split,
                        pane.vertical_split,
                        selection.pane,
                    )
                }) {
                    return Err(invalid(
                        SELECTION_RECORD_TYPE,
                        "SELECTION references a pane that does not exist",
                    ));
                }
            }
            self.views.push(view);
        }
        self.phase = ViewPhase::Start;
        Ok(())
    }

    #[cfg(test)]
    pub(crate) fn feed_record(&mut self, record_type: u16, data: &[u8]) -> Result<()> {
        self.feed_record_at(record_type, data, 0)
    }

    /// Feed one worksheet record found at byte `offset` of the Workbook
    /// stream.
    pub(crate) fn feed_record_at(
        &mut self,
        record_type: u16,
        data: &[u8],
        offset: u32,
    ) -> Result<()> {
        if record_type == WINDOW2_RECORD_TYPE {
            self.finish_current()?;
            let mut found = Vec::new();
            self.current = Some(parse_window2_reporting(data, &mut found)?);
            self.window_offset = offset;
            self.push_defects(offset, found);
            return Ok(());
        }
        let Some(view) = self.current.as_mut() else {
            return Ok(());
        };
        match record_type {
            PLV_RECORD_TYPE if matches!(self.phase, ViewPhase::Start) => {
                self.phase = ViewPhase::PageLayout;
            },
            SCL_RECORD_TYPE if matches!(self.phase, ViewPhase::Start | ViewPhase::PageLayout) => {
                view.zoom_fraction = Some(parse_scl(data)?);
                self.phase = ViewPhase::Zoom;
            },
            PANE_RECORD_TYPE
                if matches!(
                    self.phase,
                    ViewPhase::Start | ViewPhase::PageLayout | ViewPhase::Zoom
                ) =>
            {
                let mut found = Vec::new();
                view.pane = Some(parse_pane_reporting(
                    data,
                    view.has_frozen_panes(),
                    &mut found,
                )?);
                self.phase = ViewPhase::Pane;
                self.pane_offset = offset;
                self.push_defects(offset, found);
            },
            SELECTION_RECORD_TYPE => {
                let selection = parse_selection(data)?;
                if let Some(previous) = view.selections.last()
                    && previous.pane == selection.pane
                    && (previous.active_row != selection.active_row
                        || previous.active_column != selection.active_column
                        || previous.active_range_index != selection.active_range_index)
                {
                    return Err(invalid(
                        SELECTION_RECORD_TYPE,
                        "contiguous selections for one pane disagree on the active cell",
                    ));
                }
                view.selections.push(selection);
                self.phase = ViewPhase::Selections;
            },
            // [MS-XLS] 2.1.7.20.4 orders PLV, Scl, Pane and Selection; a
            // later one in the wrong place still describes this window and
            // is read where it stands, as Excel and LibreOffice read it.
            SCL_RECORD_TYPE if view.zoom_fraction.is_none() => {
                view.zoom_fraction = Some(parse_scl(data)?);
                self.push_defects(offset, vec![(WorksheetDefect::ZoomOrder, 0)]);
            },
            PANE_RECORD_TYPE if view.pane.is_none() => {
                let mut found = Vec::new();
                view.pane = Some(parse_pane_reporting(
                    data,
                    view.has_frozen_panes(),
                    &mut found,
                )?);
                self.pane_offset = offset;
                found.push((WorksheetDefect::PaneOrder, 0));
                self.push_defects(offset, found);
            },
            PLV_RECORD_TYPE => {
                self.push_defects(offset, vec![(WorksheetDefect::PageLayoutViewOrder, 0)]);
            },
            SCL_RECORD_TYPE | PANE_RECORD_TYPE => {
                return Err(invalid(
                    record_type,
                    "record is repeated in the WINDOW production",
                ));
            },
            _ => self.finish_current()?,
        }
        Ok(())
    }

    /// The deviations repaired since the last call, in record order; the
    /// caller records them as tolerated defects.
    pub(crate) fn take_defects(&mut self) -> impl Iterator<Item = ViewDefect> + '_ {
        self.defects.drain(..)
    }

    #[cfg(test)]
    pub(crate) fn finish(self) -> Result<Vec<View>> {
        self.finish_reporting().map(|(views, _)| views)
    }

    /// The parsed views and the deviations repaired since the last
    /// [`Self::take_defects`].
    pub(crate) fn finish_reporting(mut self) -> Result<(Vec<View>, Vec<ViewDefect>)> {
        self.finish_current()?;
        Ok((self.views, self.defects))
    }
}

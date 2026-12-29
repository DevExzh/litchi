//! BIFF8 sheet-local print names and primary page settings.

use super::settings::{continued, globals, unique, unsupported};
use super::{
    Area, Edit, Error, Globals, RefusalKind, Result, encode, names, read, refused, stream, u16_at,
};
use crate::cell_values::STANDARD_WIDTH;
use crate::protection::{OBJECTPROTECT_TYPE, PASSWORD_TYPE, PROTECT_TYPE, SCENPROTECT_TYPE};
use crate::sheet_ext::SHEET_EXT_RECORD_TYPE;
use crate::worksheet::layout::DEFAULT_ROW_HEIGHT_RECORD_TYPE;
use stream::{LBL, Raw};

mod defaults;
use crate::page_setup::HEADER_FOOTER_RECORD_TYPE as HEADER_FOOTER;

const PRINT_AREA: u8 = 6;
const PRINT_TITLES: u8 = 7;
// Lbl has a 16-byte prefix. The formula needs a three-byte PtgMemFunc,
// eleven bytes per area and one PtgUnion between consecutive areas.
const MAX_AREAS: usize = (8224 - 16 - 3 + 1) / 12;
const HEADER: u16 = 0x14;
const FOOTER: u16 = 0x15;

#[cold]
fn invalid(message: &'static str) -> Error {
    refused(RefusalKind::InvalidValue, message)
}

/// Primary worksheet print settings. Title bands are zero-based and inclusive.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct PrintSettings {
    /// Whether the default row height follows the workbook font.
    pub automatic_height: bool,
    /// Whether the worksheet has damaged or conflicting page text.
    pub unreadable_text: bool,
    /// Stored default row height in twips.
    pub default_row_height: Option<u16>,
    /// Standard column width in 1/256 character, overriding DefColWidth.
    pub default_column_width: Option<u16>,
    /// Separate even and first page text for the primary worksheet view.
    pub header_footer: Option<Box<crate::HeaderFooter>>,
    /// Rectangular print areas.
    pub areas: Vec<Area>,
    /// Tab color as an opaque RGB value.
    pub tab_color: Option<crate::Color>,
    /// Repeated rows.
    pub rows: Option<(u16, u16)>,
    /// Repeated columns.
    pub columns: Option<(u16, u16)>,
    /// Header text including Excel formatting codes.
    pub header: String,
    /// Footer text including Excel formatting codes.
    pub footer: String,
}

/// Worksheet page changes. Omitted fields keep their current value.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct PageChange {
    /// Explicit default row height in twips.
    pub default_row_height: Option<u16>,
    /// Standard column width in 1/256 character, overriding DefColWidth.
    pub default_column_width: Option<u16>,
    /// Separate even and first page text for the primary worksheet view.
    pub header_footer: Option<Box<crate::HeaderFooter>>,
    /// An empty list clears the print area.
    pub areas: Option<Vec<Area>>,
    /// Tab color. The inner None clears the color.
    pub tab_color: Option<Option<crate::Color>>,
    /// Zero-based inclusive repeated rows. The inner None clears the band.
    pub rows: Option<Option<(u16, u16)>>,
    /// Zero-based inclusive repeated columns. The inner None clears the band.
    pub columns: Option<Option<(u16, u16)>>,
    /// Primary header text. Empty clears it.
    pub header: Option<String>,
    /// Primary footer text. Empty clears it.
    pub footer: Option<String>,
    /// Enabling protection also protects scenarios and objects on an unprotected sheet.
    pub protect: Option<bool>,
    password: Option<u16>,
}

impl PageChange {
    /// Set the legacy sheet verifier. An empty password removes it.
    ///
    /// # Errors
    /// Refuses NUL, non-ASCII text and passwords longer than 15 characters.
    pub fn set_password(&mut self, password: &str) -> Result<()> {
        if !password.is_ascii() || password.contains('\0') || password.len() > 15 {
            return Err(invalid("expected at most 15 ASCII password characters"));
        }
        self.password = Some(crate::Builder::hash_password(password));
        Ok(())
    }
}

fn print_code(p: &[u8]) -> Option<u8> {
    (p.len() >= 16 && p[0] & 0x20 != 0 && p[3] == 1 && matches!(p[15], PRINT_AREA | PRINT_TITLES))
        .then(|| p[15])
}

// Excel stores a single PtgArea3d or a PtgMemFunc wrapping a union of areas.
fn decode(p: &[u8], bytes: &[u8], g: &Globals, sheet: usize) -> Option<Vec<Area>> {
    let mut tokens = p.get(16 + usize::from(p[14] & 1)..)?;
    if tokens.len() != usize::from(u16_at(p, 4)) {
        return None;
    }
    if let [0x29, lo, hi, body @ ..] = tokens {
        if usize::from(u16::from_le_bytes([*lo, *hi])) != body.len() {
            return None;
        }
        tokens = body;
    }
    let links = g.records[g.first(stream::EXTERN_SHEET)?].payload(bytes);
    let xti = usize::from(u16_at(tokens, 1));
    let link = links.get(2 + 6 * xti..8 + 6 * xti)?;
    let book = g
        .records
        .iter()
        .filter(|r| r.kind == stream::SUP_BOOK)
        .nth(usize::from(u16_at(link, 0)))?;
    if u16_at(book.payload(bytes), 2) != 0x401
        || [2, 4]
            .iter()
            .any(|&i| usize::from(u16_at(link, i)) != sheet)
    {
        return None;
    }
    let mut areas = Vec::new();
    loop {
        let area = read::area3d(tokens)?;
        if usize::from(u16_at(tokens, 1)) != xti
            || u16_at(tokens, 7) > 255
            || u16_at(tokens, 9) > 255
            || area.first_row > area.last_row
            || area.first_column > area.last_column
        {
            return None;
        }
        tokens = &tokens[11..];
        if !areas.is_empty() {
            tokens = tokens.strip_prefix(&[0x10])?;
        }
        areas.push(area);
        if tokens.is_empty() {
            return Some(areas);
        }
    }
}

#[derive(Default)]
struct TitleBands {
    rows: Option<(u16, u16)>,
    columns: Option<(u16, u16)>,
}

fn titles(areas: &[Area]) -> Option<TitleBands> {
    let mut bands = TitleBands::default();
    for a in areas {
        // A full-grid PtgArea3d cannot distinguish repeated columns from rows.
        if *a == Area::new(0, 0, u16::MAX, 255) {
            return None;
        }
        if (a.first_column, a.last_column) == (0, 255) && bands.rows.is_none() {
            bands.rows = Some((a.first_row, a.last_row));
        } else if (a.first_row, a.last_row) == (0, u16::MAX) && bands.columns.is_none() {
            bands.columns = Some((a.first_column, a.last_column));
        } else {
            return None;
        }
    }
    Some(bands)
}

impl PrintSettings {
    pub(in crate::sheet_features) fn read(
        bytes: &[u8],
        g: &Globals,
        sheet: usize,
        records: &[Raw],
    ) -> Self {
        let mut out = Self::default();
        for r in g.records.iter().filter(|r| r.kind == LBL) {
            let p = r.payload(bytes);
            if usize::from(u16_at(p, 8)) != sheet + 1 {
                continue;
            }
            if let Some(code) = print_code(p)
                && let Some(areas) = decode(p, bytes, g, sheet)
            {
                if code == PRINT_AREA {
                    out.areas = areas;
                } else if let Some(bands) = titles(&areas) {
                    out.rows = bands.rows;
                    out.columns = bands.columns;
                }
            }
        }
        let mut main = true;
        let mut primary = false;
        // Excel puts HeaderFooter with the page setup. Some producers put
        // it near EOF. Use the existing tab-color walk for both positions.
        for (i, r) in records.iter().enumerate() {
            match r.kind {
                stream::DIMENSIONS => main = false,
                DEFAULT_ROW_HEIGHT_RECORD_TYPE if main => {
                    let p = r.payload(bytes);
                    if p.len() == 4 {
                        out.default_row_height = Some(u16_at(p, 2));
                        out.automatic_height = p[0] & 1 == 0;
                    }
                },
                HEADER_FOOTER if primary_record(r.payload(bytes)) => {
                    let p = r.payload(bytes);
                    if primary || continued(records, i) {
                        out.unreadable_text = true;
                        out.header_footer = None;
                    } else if p.len() != 38
                        || p[28] & 3 != 0
                        || p[30..] != [0; 8]
                        || u16_at(p, 0) != HEADER_FOOTER
                    {
                        match crate::HeaderFooter::parse(p) {
                            Ok(hf) => out.header_footer = Some(Box::new(hf)),
                            Err(_) => out.unreadable_text = true,
                        }
                    }
                    primary = true;
                },
                HEADER | FOOTER if main => {
                    match crate::page_setup::parse_header_footer(r.payload(bytes), r.kind) {
                        Ok(text) if r.kind == HEADER => out.header = text,
                        Ok(text) => out.footer = text,
                        Err(_) => out.unreadable_text = true,
                    }
                },
                STANDARD_WIDTH if r.payload(bytes).len() == 2 => {
                    out.default_column_width = Some(u16_at(r.payload(bytes), 0))
                },
                SHEET_EXT_RECORD_TYPE => {
                    out.tab_color = crate::SheetExt::parse(r.payload(bytes))
                        .ok()
                        .and_then(|ext| tab_rgb(&ext, bytes, g))
                },
                _ => {},
            }
        }
        out
    }
}

fn tab_rgb(ext: &crate::SheetExt, bytes: &[u8], g: &Globals) -> Option<crate::Color> {
    let index = ext.tab_color()?;
    ext.optional()
        .filter(|opt| opt.tab_color_12() == Some(index) && stream::u32_at(opt.color(), 0) == 2)
        .map(|opt| crate::Color::new(opt.color()[4], opt.color()[5], opt.color()[6]))
        .or_else(|| read::palette(bytes, g).color(index.into()))
}

fn tab_color(
    changes: &mut Vec<(usize, usize, Vec<u8>)>,
    bytes: &[u8],
    g: &Globals,
    layout: &stream::Sheet,
    color: Option<crate::Color>,
) -> Result<()> {
    let old = unique(&layout.records, SHEET_EXT_RECORD_TYPE)?;
    if old.is_some_and(|r| r.start < layout.records[layout.dimensions].end) {
        return Err(unsupported("misplaced SheetExt record"));
    }
    let at = old.map_or_else(
        || layout.records[layout.before_rank(20, &[])].start,
        |r| r.start,
    );
    let mut out = Vec::new();
    let mut payload = if let Some(r) = old {
        let ext = crate::SheetExt::parse(r.payload(bytes))?;
        if tab_rgb(&ext, bytes, g) == color {
            return Ok(());
        }
        r.payload(bytes).to_vec()
    } else if color.is_none() {
        return Ok(());
    } else {
        crate::SheetExt::from_tab_color(None).to_payload()
    };
    if let Some(c) = color {
        // Keep the closest legacy palette entry alongside the exact RGB.
        let palette = read::palette(bytes, g);
        let (index, nearest) = palette.nearest(c);
        payload[16] = (payload[16] & 0x80) | index;
        if nearest != c || payload.len() == 40 {
            // Preserve the calculation and publishing flags in SheetExtOptional.
            if payload.len() == 20 {
                payload[12] = 40;
                payload.extend([0x80, 0, 0, 0]);
            }
            payload[20] = (payload[20] & 0x80) | index;
            payload.truncate(24);
            encode::cf_color(
                &mut payload,
                u32::from_be_bytes([0, c.red(), c.green(), c.blue()]),
            );
        }
        out = stream::record(SHEET_EXT_RECORD_TYPE, &payload)?;
    } else if payload.len() == 40 && (payload[20] & 0x80 != 0x80 || payload[21..24] != [0, 0, 0]) {
        payload[16] |= 0x7f;
        payload[20] |= 0x7f;
        payload[24..].fill(0);
        out = stream::record(SHEET_EXT_RECORD_TYPE, &payload)?;
    }
    changes.push((at, old.map_or(at, |r| r.end), out));
    Ok(())
}

fn write_name(
    package: &crate::Package,
    bytes: &mut Vec<u8>,
    sheet: usize,
    code: u8,
    change: &PageChange,
) -> Result<()> {
    let g = globals(bytes)?;
    let itab = u16::try_from(sheet + 1).map_err(|_| invalid("invalid worksheet index"))?;
    let mut old = None;
    let mut count = 0;
    let mut bands = TitleBands::default();
    for (i, r) in g.records.iter().enumerate().filter(|(_, r)| r.kind == LBL) {
        count += 1;
        let p = r.payload(bytes);
        if print_code(p) != Some(code) || u16_at(p, 8) != itab {
            continue;
        }
        if old.is_some() {
            return Err(unsupported("ambiguous print name"));
        }
        old = Some((i, count, *r));
        if code == PRINT_TITLES {
            bands = decode(p, bytes, &g, sheet)
                .and_then(|a| titles(&a))
                .ok_or_else(|| {
                    unsupported("cannot edit print titles with an unrecognized formula")
                })?;
        }
    }
    let mut repeat = Vec::new();
    let areas = if code == PRINT_AREA {
        let requested = change.areas.as_deref().unwrap_or_default();
        if let Some((_, _, r)) = old {
            match decode(r.payload(bytes), bytes, &g, sheet) {
                Some(current) if current == requested => return Ok(()),
                None if requested.is_empty() => {
                    return Err(unsupported(
                        "cannot clear a print area with an unrecognized formula",
                    ));
                },
                _ => {},
            }
        }
        requested
    } else {
        let columns = change.columns.unwrap_or(bands.columns);
        let rows = change.rows.unwrap_or(bands.rows);
        if columns == bands.columns && rows == bands.rows {
            return Ok(());
        }
        if let Some((a, b)) = columns {
            repeat.push(Area {
                first_row: 0,
                last_row: u16::MAX,
                first_column: a,
                last_column: b,
            });
        }
        if let Some((a, b)) = rows {
            repeat.push(Area {
                first_row: a,
                last_row: b,
                first_column: 0,
                last_column: 255,
            });
        }
        if titles(&repeat).is_none() {
            return Err(invalid(
                "a print title band cannot span the entire worksheet",
            ));
        }
        &repeat
    };
    if areas.is_empty() && old.is_none() {
        return Ok(());
    }
    if let Some((i, _, r)) = old {
        let p = r.payload(bytes);
        if p[0] & 0x0e != 0
            || p.len() != 16 + usize::from(p[14] & 1) + usize::from(u16_at(p, 4))
            || continued(&g.records, i)
            || g.records
                .get(i + 1)
                .is_some_and(|r| names::companion(r.kind))
        {
            return Err(unsupported("extended or continued print name"));
        }
    }
    if unique(&g.records, PROTECT_TYPE)?.is_some_and(|r| u16_at(r.payload(bytes), 0) != 0) {
        return Err(refused(
            RefusalKind::Protected,
            "the workbook structure is protected",
        ));
    }
    if areas.is_empty() {
        if let Some((_, ordinal, r)) = old {
            // Revision formulas can refer to historical Lbl slots. Their
            // ordinal space cannot be certified from the Workbook stream.
            if package.package_entry_exists(&[crate::REVISION_LOG_STREAM_NAME])? {
                return Err(unsupported(
                    "cannot verify name references in the revision log",
                ));
            }
            if crate::cell_values::references_name_from(bytes, ordinal).ok_or_else(|| {
                unsupported(
                    "cannot clear the print name because a workbook formula could not be scanned",
                )
            })? {
                return Err(unsupported(
                    "clearing this print name would break a formula referencing it or a later name",
                ));
            }
            stream::splice(bytes, r.start, r.end, &[])?;
        }
        return Ok(());
    }
    if areas.len() > MAX_AREAS
        || areas.iter().any(|a| {
            a.first_row > a.last_row || a.first_column > a.last_column || a.last_column > 255
        })
    {
        return Err(invalid("invalid BIFF8 print range"));
    }
    if old.is_none() && count >= 65535 {
        return Err(invalid("too many defined names"));
    }
    if let Some(r) = unique(&g.records, stream::EXTERN_SHEET)? {
        let p = r.payload(bytes);
        if p.len() != 2 + 6 * usize::from(u16_at(p, 0)) {
            return Err(unsupported("invalid ExternSheet"));
        }
    }
    // Keep existing name flags and the original compressed or wide identifier.
    let mut payload = if let Some((_, _, r)) = old {
        let p = r.payload(bytes);
        p[..16 + usize::from(p[14] & 1)].to_vec()
    } else {
        let mut header = vec![0; 16];
        header[0] = 0x20;
        header[3] = 1;
        header[8..10].copy_from_slice(&itab.to_le_bytes());
        header[15] = code;
        header
    };
    let (xti, changed) = Edit::internal_xti(bytes, sheet)?;
    let g = if changed { globals(bytes)? } else { g };
    let start = payload.len();
    if areas.len() > 1 {
        payload.push(0x29);
        payload.extend(((areas.len() * 12 - 1) as u16).to_le_bytes());
    }
    for (i, area) in areas.iter().enumerate() {
        payload.extend(encode::area3d(xti, *area));
        if i != 0 {
            payload.push(0x10);
        }
    }
    let length = (payload.len() - start) as u16;
    payload[4..6].copy_from_slice(&length.to_le_bytes());
    let new = stream::record(LBL, &payload)?;
    let pos = g.records.iter().find(|r| {
        r.kind == LBL
            && print_code(r.payload(bytes)) == Some(code)
            && u16_at(r.payload(bytes), 8) == itab
    });
    let at = names::append_position(&g)?;
    stream::splice(
        bytes,
        pos.map_or(at, |r| r.start),
        pos.map_or(at, |r| r.end),
        &new,
    )?;
    Ok(())
}

// A nonzero guidSView identifies a custom view, not the worksheet.
fn primary_record(p: &[u8]) -> bool {
    p.get(12..28).is_none_or(|guid| guid == [0; 16])
}

fn primary_header_footer(records: &[Raw], bytes: &[u8]) -> Result<Option<Raw>> {
    let mut primary = None;
    for (index, r) in records
        .iter()
        .enumerate()
        .filter(|(_, r)| r.kind == HEADER_FOOTER)
    {
        let p = r.payload(bytes);
        if !primary_record(p) {
            continue;
        }
        if primary.replace(*r).is_some() || continued(records, index) {
            return Err(unsupported(
                "repair duplicate or continued worksheet HeaderFooter records in Excel",
            ));
        }
    }
    Ok(primary)
}

impl Edit {
    /// Read the staged sheet settings before editing individual page sections.
    ///
    /// # Errors
    /// Returns an error for a missing sheet or unreadable page text.
    pub fn print_settings(&mut self, sheet: usize) -> Result<PrintSettings> {
        self.ensure_ready()?;
        let (g, layout) = self.sheet(sheet)?;
        let records = &layout.records;
        let mut out = PrintSettings::read(&self.stream, &g, sheet, &layout.records);
        if out.unreadable_text {
            return Err(unsupported(
                "repair the unreadable worksheet header or footer in Excel",
            ));
        }
        if out.header_footer.is_none()
            && let Some(r) = primary_header_footer(records, &self.stream)?
        {
            out.header_footer = Some(Box::new(crate::HeaderFooter::parse(
                r.payload(&self.stream),
            )?));
        }
        Ok(out)
    }

    /// Apply worksheet defaults, print ranges, page text and protection to one worksheet.
    ///
    /// # Errors
    /// Returns a typed refusal for unsupported name formulas, ambiguous records,
    /// out-of-grid references or conflicting protection settings.
    pub fn set_sheet_page(&mut self, sheet: usize, change: &PageChange) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let g = globals(&self.stream)?;
        let layout = stream::Sheet::parse(&self.stream, g.worksheet(sheet)?)?;
        let records = &layout.records[..layout.dimensions];
        let mut bytes = self.stream.clone();
        let mut changes = Vec::with_capacity(7);
        if let Some(color) = change.tab_color {
            tab_color(&mut changes, &bytes, &g, &layout, color)?;
        }
        defaults::apply(&mut bytes, &layout, change, &mut changes)?;
        if change.protect.is_some() || change.password.is_some() {
            let current = unique(records, PROTECT_TYPE)?;
            let on = current.is_some_and(|r| u16_at(r.payload(&bytes), 0) != 0);
            let was_password = unique(records, PASSWORD_TYPE)?;
            let stored = was_password.map_or(0, |r| u16_at(r.payload(&bytes), 0));
            let password = change.password.unwrap_or(stored);
            let enabled = change.protect.unwrap_or(on || password != 0);
            if !enabled && change.password.is_some_and(|p| p != 0) {
                return Err(invalid("a password requires sheet protection"));
            }
            if enabled != on {
                let mut at = records
                    .iter()
                    .find(|r| matches!(r.kind, 0x55 | 0x7d | 0xae | 0x90 | 0x9b | 0x9d))
                    .map_or(layout.records[layout.dimensions].start, |r| r.start);
                for r in records.iter().rev().filter(|r| {
                    matches!(
                        r.kind,
                        PROTECT_TYPE | SCENPROTECT_TYPE | OBJECTPROTECT_TYPE | PASSWORD_TYPE
                    )
                }) {
                    unique(records, r.kind)?;
                    at = r.start;
                    changes.push((r.start, r.end, Vec::new()));
                }
                if enabled {
                    let mut replacement = Vec::new();
                    for kind in [PROTECT_TYPE, SCENPROTECT_TYPE, OBJECTPROTECT_TYPE] {
                        replacement.extend(stream::record(kind, &1u16.to_le_bytes())?);
                    }
                    if password != 0 {
                        replacement.extend(stream::record(PASSWORD_TYPE, &password.to_le_bytes())?);
                    }
                    changes.push((at, at, replacement));
                }
            } else if on && password != stored {
                // Updating only the verifier must preserve the producer's object
                // and scenario permissions, including absent or zero flags.
                let at = if let Some(r) = was_password {
                    r.start
                } else {
                    records
                        .iter()
                        .rev()
                        .find(|r| {
                            matches!(r.kind, PROTECT_TYPE | SCENPROTECT_TYPE | OBJECTPROTECT_TYPE)
                        })
                        .ok_or_else(|| unsupported("missing sheet protection record"))?
                        .end
                };
                let out = if password == 0 {
                    Vec::new()
                } else {
                    stream::record(PASSWORD_TYPE, &password.to_le_bytes())?
                };
                changes.push((at, was_password.map_or(at, |r| r.end), out));
            }
        }
        if let Some(text) = change.header_footer.as_deref() {
            if text.sheet_view_guid().is_some() {
                return Err(invalid("use the primary worksheet header and footer"));
            }
            let old = primary_header_footer(&layout.records, &bytes)?;
            let mut payload = text.to_payload()?;
            let at = if let Some(r) = old {
                let previous = r.payload(&bytes);
                crate::HeaderFooter::parse(previous)?;
                // Keep the future-record header and Excel's reserved flags.
                payload[..28].copy_from_slice(&previous[..28]);
                payload[28] |= previous[28] & 0xf0;
                payload[29] = previous[29];
                r.start
            } else {
                records
                    .iter()
                    .rev()
                    .find(|r| {
                        matches!(
                            r.kind,
                            stream::WS_BOOL
                                | stream::SYNC
                                | stream::LPR
                                | stream::HORIZONTAL_PAGE_BREAKS
                                | stream::VERTICAL_PAGE_BREAKS
                                | HEADER
                                | FOOTER
                                | 0x83
                                | 0x84
                                | 0x26..=0x29 | 0xa1
                        )
                    })
                    .ok_or_else(|| unsupported("missing worksheet globals"))?
                    .end
            };
            changes.push((
                at,
                old.map_or(at, |r| r.end),
                stream::record(HEADER_FOOTER, &payload)?,
            ));
        }
        for (kind, text) in [(FOOTER, &change.footer), (HEADER, &change.header)] {
            if let Some(text) = text {
                let old = unique(records, kind)?;
                if old
                    .and_then(|r| {
                        crate::page_setup::parse_header_footer(r.payload(&bytes), kind).ok()
                    })
                    .unwrap_or_default()
                    == *text
                {
                    continue;
                }
                if text.contains('\0') || text.encode_utf16().count() > 255 {
                    return Err(invalid(
                        "header and footer allow up to 255 UTF-16 units without NUL",
                    ));
                }
                let at = if let Some(record) = old {
                    record.start
                } else {
                    records
                        .iter()
                        .rev()
                        .find(|r| {
                            matches!(
                                r.kind,
                                stream::WS_BOOL
                                    | stream::SYNC
                                    | stream::LPR
                                    | stream::HORIZONTAL_PAGE_BREAKS
                                    | stream::VERTICAL_PAGE_BREAKS
                            ) || (kind == FOOTER && r.kind == HEADER)
                        })
                        .ok_or_else(|| unsupported("missing worksheet globals"))?
                        .end
                };
                let mut out = Vec::new();
                if text.is_empty() {
                    out = stream::record(kind, &[])?;
                } else {
                    crate::writer::biff::write_header_footer(&mut out, kind, text)?;
                }
                changes.push((at, old.map_or(at, |r| r.end), out));
            }
        }
        // Offsets belong to the original worksheet. At a shared insertion
        // point apply protection, footer and header in reverse wire order.
        while let Some((i, _)) = changes
            .iter()
            .enumerate()
            .min_by_key(|(_, (start, end, _))| std::cmp::Reverse((*start, *end)))
        {
            let (start, end, record) = changes.remove(i);
            stream::splice(&mut bytes, start, end, &record)?;
        }
        if change.areas.is_some() {
            write_name(&self.base, &mut bytes, sheet, PRINT_AREA, change)?;
        }
        if change.rows.is_some() || change.columns.is_some() {
            write_name(&self.base, &mut bytes, sheet, PRINT_TITLES, change)?;
        }
        self.stream = bytes;
        self.operations = next;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn book() -> Edit {
        let mut builder = crate::Builder::new();
        builder.add_worksheet("A").unwrap();
        let other = builder.add_worksheet("O'Brien x").unwrap();
        builder.write_formula(other, 0, 7, "A1").unwrap();
        let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
        let mut change = PageChange {
            areas: Some(vec![Area::new(0, 0, 1, 1)]),
            ..Default::default()
        };
        edit.set_sheet_page(0, &change).unwrap();
        change.areas = Some(vec![Area::new(0, 0, 2, 2)]);
        edit.set_sheet_page(1, &change).unwrap();
        edit
    }

    fn formula(edit: &mut Edit, tokens: [u8; 5]) {
        let (_, layout) = edit.sheet(1).unwrap();
        let record = layout.records.iter().find(|r| r.kind == 6).unwrap();
        assert_eq!(u16_at(record.payload(&edit.stream), 20), 5);
        edit.stream[record.start + 26..record.end].copy_from_slice(&tokens);
    }

    #[test]
    fn removing_a_referenced_or_earlier_print_name_is_atomic() {
        let mut edit = book();
        formula(&mut edit, [0x43, 2, 0, 0, 0]);
        let clear = PageChange {
            areas: Some(vec![]),
            header: Some("Changed".into()),
            ..Default::default()
        };
        for sheet in [0, 1] {
            let original = edit.stream.clone();
            let operations = edit.operations;
            assert!(matches!(
                edit.set_sheet_page(sheet, &clear),
                Err(Error::Refused(_))
            ));
            assert_eq!(edit.stream, original);
            assert_eq!(edit.operations, operations);
        }
        formula(&mut edit, [0xff, 0, 0, 0, 0]);
        assert!(matches!(
            edit.set_sheet_page(0, &clear),
            Err(Error::Refused(_))
        ));
        // An earlier reference is unaffected, as is an unreferenced later user name.
        formula(&mut edit, [0x43, 1, 0, 0, 0]);
        edit.add_defined_name("Unused", "2", None).unwrap();
        edit.set_sheet_page(1, &clear).unwrap();
        let saved = edit.commit().unwrap().into_package();
        assert!(saved.reader_ref().unwrap().print_area(1).is_none());
        assert!(
            saved
                .reader_ref()
                .unwrap()
                .defined_name("Unused", None)
                .is_some()
        );
    }

    #[test]
    fn only_removing_the_last_title_band_can_shift_a_name() {
        let mut edit = book();
        let mut change = PageChange {
            columns: Some(Some((0, 1))),
            rows: Some(Some((0, 3))),
            ..Default::default()
        };
        edit.set_sheet_page(0, &change).unwrap();
        formula(&mut edit, [0x23, 3, 0, 0, 0]);
        change.columns = Some(None);
        edit.set_sheet_page(0, &change).unwrap();
        change.rows = Some(None);
        assert!(matches!(
            edit.set_sheet_page(0, &change),
            Err(Error::Refused(_))
        ));
        assert!(
            edit.commit()
                .unwrap()
                .package()
                .reader_ref()
                .unwrap()
                .print_titles(0)
                .is_some()
        );
    }

    #[test]
    fn opaque_print_area_cannot_be_cleared() {
        let mut edit = book();
        let g = globals(&edit.stream).unwrap();
        let label = g.records[g.first(LBL).unwrap()];
        edit.stream[label.start + 20] = 0x3d; // PtgAreaErr3d
        let change = PageChange {
            areas: Some(vec![]),
            ..Default::default()
        };
        let err = edit.set_sheet_page(0, &change).unwrap_err();
        assert!(matches!(err,Error::Refused(r) if r.reason().contains("unrecognized formula")));
    }

    #[test]
    fn empty_page_text_uses_excel_records_and_noop_clears_keep_them() {
        let package = crate::Package::from_bytes(include_bytes!(
            "../../../../../test-data/ole/xls/SimpleWithPrintArea.xls"
        ))
        .unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        let mut change = PageChange {
            header: Some("&CReport".into()),
            footer: Some("&R&P".into()),
            ..Default::default()
        };
        edit.set_sheet_page(0, &change).unwrap();
        change.header = Some(String::new());
        change.footer = Some(String::new());
        edit.set_sheet_page(0, &change).unwrap();
        let (_, layout) = edit.sheet(0).unwrap();
        for kind in [HEADER, FOOTER] {
            assert!(
                unique(&layout.records, kind)
                    .unwrap()
                    .unwrap()
                    .payload(&edit.stream)
                    .is_empty()
            );
        }
        assert!(edit.commit().unwrap().patch().is_noop());
    }

    #[test]
    fn equal_tab_rgb_preserves_an_indexed_color() {
        let mut edit = book();
        let mut page = PageChange {
            tab_color: Some(Some(crate::Color::new(18, 52, 86))),
            ..Default::default()
        };
        edit.set_sheet_page(0, &page).unwrap();
        let (g, layout) = edit.sheet(0).unwrap();
        let ext = unique(&layout.records, SHEET_EXT_RECORD_TYPE)
            .unwrap()
            .unwrap();
        let p = &mut edit.stream[ext.start + 4..ext.end];
        let index = p[16] & 0x7f;
        p[24..28].copy_from_slice(&1u32.to_le_bytes());
        p[28..32].copy_from_slice(&u32::from(index).to_le_bytes());
        let before = edit.stream.clone();
        let reported = PrintSettings::read(&before, &g, 0, &layout.records);
        assert!(reported.tab_color.is_some());
        page.tab_color = Some(reported.tab_color);
        page.header = Some("Different".into());
        edit.set_sheet_page(0, &page).unwrap();
        let (_, after) = edit.sheet(0).unwrap();
        let color = unique(&after.records, SHEET_EXT_RECORD_TYPE)
            .unwrap()
            .unwrap();
        assert_eq!(color.payload(&edit.stream), ext.payload(&before));
    }
}

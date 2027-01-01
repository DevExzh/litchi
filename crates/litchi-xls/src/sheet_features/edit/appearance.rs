//! Copy-on-write cell formatting. Only the selected cells' two-byte XF
//! references change in the cell table, even in packed runs and formulas.

use super::settings::{continued, globals, unique, unsupported};
use super::{Edit, Error, Globals, RefusalKind, Result, Sheet, refused, stream, u16_at, u32_at};
use crate::cell_values::{FormatChange, Reference};
use crate::font::{FONT_RECORD_TYPE as FONT, logical_font_index};
use crate::leniency::{Leniency, ToleranceLog};
use crate::number_format::{FORMAT_RECORD as FORMAT, XF_RECORD as XF, XFCRC_RECORD};
use crate::records::{BoundSheetRecord, CellRecord, Encoding, SharedStringTable};
use crate::{Color, Font, FontEscapement, FontUnderline, Formatting, Palette};
use std::collections::{BTreeMap, HashMap, HashSet};
use stream::{EXT_SST, INDEX, Raw, SST};

mod chart;
mod column;
pub use column::ColumnFormat;
mod palette;
mod runs;
pub use runs::{RichCell, RunEdit};

/// Font attributes to change on an individual cell. Omitted fields retain
/// the source font's other properties, including its script and character set.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct FontChange {
    /// Bold (weight 700) or normal (weight 400).
    pub bold: Option<bool>,
    /// Italic text.
    pub italic: Option<bool>,
    /// Baseline, superscript or subscript.
    pub escapement: Option<FontEscapement>,
    /// Struck-out text.
    pub strike: Option<bool>,
    /// Underline style. Use [`FontUnderline::None`] to remove an underline.
    pub underline: Option<FontUnderline>,
    /// RGB color. The nearest palette entry substitutes when all entries are in use.
    pub color: Option<Color>,
    /// Font height in twentieths of a point, from 20 through 8191.
    pub height_twips: Option<u16>,
    /// Typeface name of 1 through 31 UTF-16 code units.
    pub name: Option<String>,
}

impl FontChange {
    /// Whether this typeface name can be assigned to a BIFF8 cell.
    #[must_use]
    pub fn is_valid_name(name: &str) -> bool {
        !name.trim().is_empty() && !name.contains('\0') && name.encode_utf16().count() <= 31
    }
}

/// A single formatting assignment for one or more stored BIFF8 cells.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct CellAppearance {
    /// Font attributes.
    pub font: FontChange,
    /// An Excel number format code, or `General` for the default.
    /// Excel displays the built-in `m/d/yyyy` (ID 14) as the system short date.
    pub number_format: Option<String>,
    /// Alignment, borders, fill and protection to apply with the change.
    pub format: FormatChange,
}

fn invalid(reason: &'static str) -> Error {
    refused(RefusalKind::InvalidValue, reason)
}

impl FontChange {
    fn validate(&self) -> Result<()> {
        if self.height_twips.is_some_and(|n| !(20..=8191).contains(&n)) {
            return Err(invalid("font height must be 20 through 8191 twips"));
        }
        if self
            .name
            .as_deref()
            .is_some_and(|s| !FontChange::is_valid_name(s))
        {
            return Err(invalid("invalid BIFF8 font name"));
        }
        Ok(())
    }
}

impl CellAppearance {
    fn validate(&self) -> Result<()> {
        self.font.validate()?;
        if self
            .number_format
            .as_deref()
            .is_some_and(|code| !crate::NumberFormat::is_valid_code(code))
        {
            return Err(invalid("invalid BIFF8 number format code"));
        }
        Ok(())
    }
}

impl crate::Commit {
    /// Apply formatting to cells in the published workbook, returning one
    /// exact patch from the original workbook to the formatted result.
    ///
    /// This lets an insertion supply its own cells to the appearance writer.
    /// The resulting worksheet-feature patch retains only the two endpoints.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Edit::set_cell_appearance`] and [`Edit::commit`].
    pub fn with_cell_appearance(
        self,
        targets: &[(usize, Reference)],
        change: &CellAppearance,
    ) -> Result<super::Commit> {
        let (package, original) = self.into_parts();
        let mut edit = package.edit_sheet_features()?;
        edit.set_cell_appearance(targets, change)?;
        let mut result = edit.commit()?;
        result.patch.before = original.before().into();
        result.diagnostics.changed = !result.patch.is_noop();
        result.diagnostics.operations += original.operation_count();
        Ok(result)
    }
}

impl Edit {
    /// Change the appearance of stored cells, identified by zero-based tab
    /// positions and references. Reuse identical fonts and XFs, appending
    /// private resources where needed. No shared resource is overwritten.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous cells, merged cells without their
    /// anchor, continued records, rich-text font
    /// overrides and inconsistent XF extensions. A refusal leaves every staged record unchanged.
    pub fn set_cell_appearance(
        &mut self,
        targets: &[(usize, Reference)],
        change: &CellAppearance,
    ) -> Result<()> {
        self.apply_appearance(targets, change, false)
    }

    fn apply_appearance(
        &mut self,
        targets: &[(usize, Reference)],
        change: &CellAppearance,
        replacing_runs: bool,
    ) -> Result<()> {
        change.validate()?;
        if targets.is_empty() {
            return Err(invalid("a cell appearance change needs a target"));
        }
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let globals = globals(&self.stream)?;
        if change.format.quote_prefix.is_some()
            || (targets.len() > 4096
                && change.format.fill_foreground.is_some()
                && change.number_format.is_none()
                && change.font == FontChange::default())
        {
            let mut checked = HashSet::new();
            for &(sheet, _) in targets {
                if checked.insert(sheet) {
                    let layout = Sheet::parse(&self.stream, globals.worksheet(sheet)?)?;
                    super::merges::editable(&self.stream, &globals, &layout)?;
                }
            }
        }
        let mut styles = Styles::read(&self.stream, &globals)?;
        let mut substitutions = Vec::new();
        let mut adjusted;
        let mut allocated = false;
        let needs_palette = [
            change.font.color,
            change.format.fill_foreground,
            change.format.fill_background,
        ]
        .into_iter()
        .flatten()
        .any(|c| !styles.palette.palette_colors().contains(&c));
        let change = if needs_palette {
            adjusted = change.clone();
            allocated =
                styles.allocate(&self.stream, &globals, &mut adjusted, &mut substitutions)?;
            &adjusted
        } else {
            change
        };
        let mut references =
            (change.font != FontChange::default()).then_some(&mut styles.font_references);
        let locations = resolve(
            &self.stream,
            &globals,
            targets,
            styles.xfs.len(),
            references.as_deref_mut(),
            "inline text requires a rich-text edit",
        )?;
        if locations.fields.len() != targets.len() {
            return Err(unsupported(
                "cell appearance requires an existing stored cell",
            ));
        }
        if let Some(references) = references {
            let strings = shared_strings(&self.stream, &globals, references)?;
            // The whole-string setter replaces every run below. Only a
            // standalone XF edit would leave old font overrides in effect.
            if !replacing_runs
                && locations
                    .strings
                    .iter()
                    .any(|&n| !matches!(strings.properties.get(n as usize), Some(None)))
            {
                return Err(unsupported("font assignments require plain shared strings"));
            }
        }
        let mut output = self.stream.clone();
        let mut remap = HashMap::new();
        let number = change
            .number_format
            .as_deref()
            .map(|code| styles.number_format(code))
            .transpose()?;
        for (offset, old, _) in locations.fields {
            let new = match remap.get(&old) {
                Some(index) => *index,
                None => {
                    let index = styles.change(old, change, number)?;
                    remap.insert(old, index);
                    index
                },
            };
            output[offset..offset + 2].copy_from_slice(&new.to_le_bytes());
        }
        let palette = allocated.then(|| styles.palette.clone());
        styles.publish(&mut output, &globals)?;
        if let Some(palette) = palette
            && output != self.stream
        {
            palette::publish(&mut output, &palette)?;
        }
        self.substitutions.extend(substitutions);
        self.stream = output;
        self.operations = next;
        Ok(())
    }
}

struct Locations {
    fields: Vec<(usize, u16, usize)>,
    strings: HashSet<u32>,
    text_cells: usize,
}

/// Resolve the full target set before authoring a resource. Validate all
/// catalog extents so a second tab cannot alias the selected substream.
/// Reject dangling XF references that an append could accidentally activate.
fn resolve(
    bytes: &[u8],
    globals: &Globals,
    targets: &[(usize, Reference)],
    xf_count: usize,
    mut references: Option<&mut FontReferences>,
    inline_error: &'static str,
) -> Result<Locations> {
    let mut wanted = BTreeMap::new();
    for (i, &(sheet, cell)) in targets.iter().enumerate() {
        if wanted
            .insert((sheet, cell.row(), u16::from(cell.column())), (i, false))
            .is_some()
        {
            return Err(invalid("duplicate cell target"));
        }
    }
    let mut out = Locations {
        fields: Vec::new(),
        strings: HashSet::new(),
        text_cells: 0,
    };
    let mut names = HashSet::new();
    let mut bounds: Vec<_> = globals.bounds.iter().enumerate().collect();
    bounds.sort_unstable_by_key(|(_, b)| b.position);
    let mut end = globals.end();
    for (sheet, bound) in bounds {
        let tab = BoundSheetRecord::parse(bound.record.payload(bytes), &Encoding::Utf16Le)
            .map_err(|_| unsupported("unrecognized worksheet catalog entry"))?;
        if bound.position < end || !names.insert(crate::sheet_name::key(&tab.name)) {
            return Err(unsupported("ambiguous worksheet catalog"));
        }
        let targeted = wanted
            .range((sheet, 0, 0)..=(sheet, u16::MAX, u16::MAX))
            .next()
            .is_some();
        if bound.kind == 2 {
            if targeted {
                return Err(unsupported("a chart sheet has no editable worksheet cells"));
            }
            end = stream::chart_sheet_end(bytes, bound.position)?;
            if let Some(refs) = references.as_deref_mut() {
                refs.chart(&bytes[bound.position..end]);
            }
            continue;
        }
        let start = globals.worksheet(sheet)?;
        let layout = Sheet::parse(bytes, start)?;
        let records = &layout.records;
        let bof = records[0].payload(bytes);
        if bof.len() != 16
            || u16_at(bof, 0) != 0x0600
            || u16_at(bof, 2) != 0x0010
            || unique(records, stream::WS_BOOL)?.is_some_and(|r| {
                r.payload(bytes).len() != 2 || u16_at(r.payload(bytes), 0) & 0x10 != 0
            })
        {
            return Err(unsupported(
                "cell formatting requires an ordinary BIFF8 worksheet",
            ));
        }
        end = records[layout.eof()].end;
        if targeted {
            check_merges(bytes, records, sheet, &wanted)?;
        }
        for (i, r) in records.iter().enumerate() {
            let p = r.payload(bytes);
            if let Some(refs) = references.as_deref_mut() {
                refs.worksheet_record(bytes, records, i);
            }
            // Appending an XF must not turn a dangling row or column
            // default into a reference to the new style.
            let default_xf = match r.kind {
                0x007d if p.len() >= 8 => Some(u16_at(p, 6)),
                0x0208 if p.len() >= 16 && p[12] & 0x80 != 0 => Some(u16_at(p, 14) & 0xfff),
                _ => None,
            };
            if default_xf.is_some_and(|id| usize::from(id) >= xf_count) {
                return Err(unsupported("row or column default references a missing XF"));
            }
            let mut visit = |cell: crate::records::MeasuredCell, stride: usize| -> Result<()> {
                if usize::from(cell.xf_index) >= xf_count {
                    return Err(unsupported("a cell references a missing XF"));
                }
                let Some((target, seen)) = wanted.get_mut(&(sheet, cell.row, cell.col)) else {
                    return Ok(());
                };
                if std::mem::replace(seen, true)
                    || continued(records, i)
                    || i <= layout.dimensions
                    || i >= layout.cells_end
                {
                    return Err(unsupported("ambiguous or continued cell record"));
                }
                if stride == 0 {
                    let size = match r.kind {
                        0x0201 => 6,
                        0x0203 => 14,
                        0x0205 => 8,
                        0x027e | 0x00fd => 10,
                        0x0006 => 22 + usize::from(u16_at(p, 20)),
                        _ => return Err(unsupported(inline_error)),
                    };
                    if p.len() != size {
                        return Err(unsupported("unrecognized cell record suffix"));
                    }
                }
                if r.kind == 0x00fd {
                    out.strings.insert(u32_at(p, 6));
                    out.text_cells += 1;
                }
                let offset = r.start + 8 + usize::from(cell.col - u16_at(p, 2)) * stride;
                out.fields.push((offset, cell.xf_index, *target));
                Ok(())
            };
            match r.kind {
                0x00bd | 0x00be => {
                    let mut result = Ok(());
                    if r.kind == 0x00bd {
                        CellRecord::visit_mul_rk_measured(p, |cell, _| {
                            if result.is_ok() {
                                result = visit(cell, 6);
                            }
                        })?;
                    } else {
                        CellRecord::visit_mul_blank_measured(p, |cell| {
                            if result.is_ok() {
                                result = visit(cell, 2);
                            }
                        })?;
                    }
                    result?;
                },
                0x0201 | 0x0203 | 0x0205 | 0x027e | 0x00fd | 0x0006 | 0x0204 | 0x00d6 => {
                    let cell = CellRecord::measure(r.kind, p, &Encoding::Utf16Le)?;
                    visit(cell, 0)?;
                },
                _ => {},
            }
        }
        if let Some(index) = unique(records, INDEX)? {
            let p = index.payload(bytes);
            let parsed = crate::WorksheetIndexRecord::parse_payload(p, bytes.len() as u64)
                .map_err(|_| unsupported("unrecognized worksheet Index layout"))?;
            let points_to = |pos: u32, kind| {
                records
                    .binary_search_by_key(&(pos as usize), |r| r.start)
                    .is_ok_and(|i| records[i].kind == kind)
            };
            let width = parsed.default_column_width_position();
            if !records.iter().take(8).any(|r| *r == index)
                || (width != 0 && !points_to(width, 0x0055))
                || parsed
                    .dbcell_positions()
                    .iter()
                    .any(|&pos| !points_to(pos, 0x00d7))
            {
                return Err(unsupported(
                    "the Index does not address this worksheet's records",
                ));
            }
        }
    }
    Ok(out)
}

/// A merged region displays its top-left cell. A covered cell can be
/// formatted as part of a selection that also owns the displayed value.
fn check_merges(
    bytes: &[u8],
    records: &[Raw],
    sheet: usize,
    wanted: &BTreeMap<(usize, u16, u16), (usize, bool)>,
) -> Result<()> {
    use crate::merged_cells::{RECORD_TYPE, parse_mergecells_record};
    let mut ranges = Vec::new();
    let mut claimed = HashSet::new();
    for (i, record) in records
        .iter()
        .enumerate()
        .filter(|(_, r)| r.kind == RECORD_TYPE)
    {
        let payload = record.payload(bytes);
        let count = usize::from(u16_at(payload, 0));
        if continued(records, i) || count > 1027 || payload.len() != 2 + 8 * count {
            return Err(unsupported("unrecognized MergeCells record"));
        }
        ranges.clear();
        parse_mergecells_record(payload, &mut ranges)?;
        for range in &ranges {
            let anchor = (sheet, range.first_row, range.first_col);
            let last = (sheet, range.last_row, range.last_col);
            if range.first_row > range.last_row
                || range.first_col > range.last_col
                || range.last_col > 255
            {
                return Err(unsupported("invalid merged cell range"));
            }
            for (&cell, _) in wanted.range(anchor..=last) {
                if !range.contains(cell.1, cell.2) {
                    continue;
                }
                if !claimed.insert(cell) {
                    return Err(unsupported(
                        "the cell belongs to overlapping merged regions",
                    ));
                }
                if !wanted.contains_key(&anchor) {
                    return Err(unsupported(
                        "formatting a merged cell requires its top-left cell",
                    ));
                }
            }
        }
    }
    Ok(())
}

/// Appending a font can give an existing dangling index a meaning. Track
/// the indices separately from XF references and check each prospective
/// slot, so reusing an existing font remains safe.
#[derive(Default)]
struct FontReferences {
    used: HashSet<u16>,
    opaque: bool,
    highest_string: Option<u32>,
}

impl FontReferences {
    fn chart(&mut self, bytes: &[u8]) {
        self.opaque |= crate::chart::visit_fonts(bytes, |id| {
            self.used.insert(id);
        })
        .is_err();
    }

    fn worksheet_record(&mut self, bytes: &[u8], records: &[Raw], index: usize) {
        let record = records[index];
        let payload = record.payload(bytes);
        match record.kind {
            0x00fd => self.highest_string = self.highest_string.max(Some(u32_at(payload, 6))),
            stream::BOF if index != 0 => self.chart(record.bytes(bytes)),
            crate::phonetic_info::PHONETIC_INFO_RECORD_TYPE => {
                // PhoneticInfo starts with the font index in Phs.
                self.opaque |= payload.len() < 2;
                self.used.insert(u16_at(payload, 0));
            },
            stream::TXO => {
                let parts = records[index + 1..]
                    .iter()
                    .take_while(|r| r.kind == stream::CONTINUE)
                    .map(|r| r.payload(bytes));
                self.opaque |= crate::comments::visit_txo_fonts(payload, parts, |id| {
                    self.used.insert(id);
                })
                .is_err();
            },
            // Inline rich strings have no shared string table entry.
            0x00d6 => self.opaque = true,
            0x0204 if payload.get(8).is_some_and(|flags| flags & 0x0c != 0) => self.opaque = true,
            _ => {},
        }
    }
}

fn shared_strings(
    bytes: &[u8],
    globals: &Globals,
    refs: &mut FontReferences,
) -> Result<SharedStringTable> {
    let Some(start) = globals.first(SST) else {
        return Ok(SharedStringTable {
            strings: Vec::new(),
            properties: Vec::new(),
            total_count: 0,
        });
    };
    let mut end = start + 1;
    while globals
        .records
        .get(end)
        .is_some_and(|r| r.kind == stream::CONTINUE)
    {
        end += 1;
    }
    let bytes = &bytes[globals.records[start].start..globals.records[end - 1].end];
    let records = litchi_biff::Records::new(bytes, Default::default())
        .map_err(crate::Error::from)?
        .collect::<std::result::Result<Vec<_>, _>>()
        .map_err(crate::Error::from)?;
    let mut report = crate::ToleranceReport::default();
    let (strings, _) =
        SharedStringTable::parse_from_records_tolerant(&records, &Encoding::Utf16Le, &mut report)?;
    refs.opaque |= report.count(crate::SharedStringDefect::FormattingRun) != 0;
    for properties in strings.properties.iter().flatten() {
        refs.used
            .extend(properties.formatting_runs.iter().map(|run| run.font_index));
        if let Some(phonetic) = &properties.phonetic {
            refs.used.insert(phonetic.font_index);
        }
    }
    Ok(strings)
}

/// The source tables and their prospective tails. Physical font positions
/// skip logical index four. Existing XFs and fonts are never modified.
struct Styles {
    formatting: Formatting,
    palette: Palette,
    fonts: Vec<Vec<u8>>,
    font_references: FontReferences,
    xfs: Vec<Vec<u8>>,
    font_end: usize,
    format_end: usize,
    xf_end: usize,
    new_fonts: Vec<u8>,
    new_formats: Vec<u8>,
    format_ids: Vec<(String, u16)>,
    new_xfs: Vec<u8>,
    new_extensions: Vec<crate::XfExt>,
}

fn table(globals: &Globals, kind: u16) -> Result<&[Raw]> {
    let Some(first) = globals.first(kind) else {
        return Ok(&[]);
    };
    let last = globals
        .records
        .iter()
        .rposition(|r| r.kind == kind)
        .unwrap_or(first);
    let group = &globals.records[first..=last];
    if continued(&globals.records, last) || group.iter().any(|r| r.kind != kind) {
        return Err(unsupported("split or continued formatting table"));
    }
    Ok(group)
}

fn physical(index: u16) -> usize {
    usize::from(index) - usize::from(index > 4)
}

fn checksum(xfs: &[Vec<u8>]) -> u32 {
    let mut crc = litchi_core::mso_crc32::MsoCrc32::new();
    for xf in xfs {
        crc.update(xf);
    }
    crc.finalize()
}

impl Styles {
    #[inline(never)]
    fn read(bytes: &[u8], globals: &Globals) -> Result<Self> {
        let records = litchi_biff::Records::new(&bytes[..globals.end()], Default::default())
            .map_err(crate::Error::from)?
            .collect::<std::result::Result<Vec<_>, _>>()
            .map_err(crate::Error::from)?;
        let mut log = ToleranceLog::new(Leniency::Strict);
        let formatting = Formatting::parse_globals(&records, &mut log)?;
        let palette = match unique(&globals.records, stream::PALETTE)? {
            Some(r) => Palette::parse_tolerant(r.payload(bytes), 0, log.report_mut())?,
            None => Palette::default(),
        };
        let fonts = table(globals, FONT)?;
        let formats = table(globals, FORMAT)?;
        let xfs = table(globals, XF)?;
        if fonts.len() < 4 || xfs.len() < 16 || xfs.len() != formatting.extended_formats().len() {
            return Err(unsupported("incomplete BIFF8 formatting tables"));
        }
        let font_end = fonts[fonts.len() - 1].end;
        let format_end = formats.last().map_or(font_end, |r| r.end);
        let xf_end = xfs[xfs.len() - 1].end;
        if formats.first().is_some_and(|r| r.start < font_end) || xfs[0].start < format_end {
            return Err(unsupported("out-of-order BIFF8 formatting tables"));
        }
        let mut font_data = Vec::new();
        for (i, r) in fonts.iter().enumerate() {
            let p = r.payload(bytes);
            Font::parse_record(logical_font_index(i)?, p, &mut log)?;
            font_data.push(p.to_vec());
        }
        if !log.into_report().is_clean()
            || formatting
                .extended_formats()
                .iter()
                .any(|xf| physical(xf.font_index()) >= fonts.len())
        {
            return Err(unsupported(
                "formatting depends on a repaired workbook resource",
            ));
        }
        let xfs: Vec<_> = xfs.iter().map(|r| r.payload(bytes).to_vec()).collect();
        if let Some(crc) = unique(&globals.records, XFCRC_RECORD)?
            && (crc.start != xf_end || u32_at(crc.payload(bytes), 16) != checksum(&xfs))
        {
            return Err(unsupported("invalid XF checksum"));
        }
        if globals.records.iter().filter(|r| r.kind == SST).count() > 1
            || globals
                .records
                .iter()
                .enumerate()
                .any(|(i, r)| r.kind == stream::BOUND_SHEET && continued(&globals.records, i))
        {
            return Err(unsupported("ambiguous global record ownership"));
        }
        if let Some(ext) = unique(&globals.records, EXT_SST)?
            && globals.ext_sst_buckets(bytes, ext).is_none()
        {
            return Err(unsupported("unrecognized shared string index"));
        }
        Ok(Self {
            formatting,
            palette,
            fonts: font_data,
            font_references: FontReferences::default(),
            xfs,
            font_end,
            format_end,
            xf_end,
            new_fonts: Vec::new(),
            new_formats: Vec::new(),
            format_ids: Vec::new(),
            new_xfs: Vec::new(),
            new_extensions: Vec::new(),
        })
    }

    #[inline(never)]
    fn number_format(&mut self, code: &str) -> Result<u16> {
        if code.eq_ignore_ascii_case("General") {
            return Ok(0);
        }
        let formats = self.formatting.number_formats();
        if let Some(found) = formats.iter().find(|f| f.code() == code) {
            return Ok(found.id());
        }
        // Locale-specific aliases are not portable. An explicit FORMAT
        // can also override a built-in identifier ([MS-XLS] 2.4.126).
        if let Some(id) = (1u16..=22).chain(37..=49).find(|&id| {
            litchi_sheet::number_format::builtin(u32::from(id)) == Some(code)
                && self.formatting.number_format(id).is_none()
        }) {
            return Ok(id);
        }
        if let Some((_, id)) = self.format_ids.iter().find(|(text, _)| text == code) {
            return Ok(*id);
        }
        if formats.len() + self.format_ids.len() >= 218 {
            return Err(unsupported("the number format table is full"));
        }
        let id = (164..=392)
            .find(|&id| {
                self.formatting.number_format(id).is_none()
                    && self.format_ids.iter().all(|(_, used)| *used != id)
            })
            .ok_or_else(|| unsupported("no custom format identifier remains"))?;
        crate::writer::biff::write_format_record(&mut self.new_formats, id, code)?;
        self.format_ids.push((code.to_owned(), id));
        Ok(id)
    }

    fn font(&mut self, index: u16, change: &FontChange) -> Result<u16> {
        let original = &self.fonts[physical(index)];
        let mut p = original.clone();
        if let Some(height) = change.height_twips {
            p[..2].copy_from_slice(&height.to_le_bytes());
        }
        for (flag, value) in [(2, change.italic), (8, change.strike)] {
            if let Some(on) = value {
                p[2] = (p[2] & !flag) | if on { flag } else { 0 };
            }
        }
        if let Some(color) = change.color
            && self.palette.color(u16_at(&p, 4)) != Some(color)
        {
            let id = (8..=63)
                .find(|&id| self.palette.color(id) == Some(color))
                .ok_or_else(|| invalid("the font color is outside the workbook palette"))?;
            p[4..6].copy_from_slice(&id.to_le_bytes());
        }
        if let Some(on) = change.bold
            && (u16_at(&p, 6) >= 700) != on
        {
            p[2] = (p[2] & !1) | u8::from(on);
            p[6..8].copy_from_slice(&if on { 700_u16 } else { 400 }.to_le_bytes());
        }
        if let Some(script) = change.escapement {
            // [MS-XLS] 2.4.122 Font.sss.
            let value: u16 = match script {
                FontEscapement::Normal => 0,
                FontEscapement::Superscript => 1,
                FontEscapement::Subscript => 2,
            };
            p[8..10].copy_from_slice(&value.to_le_bytes());
        }
        if let Some(underline) = change.underline {
            let code = match underline {
                FontUnderline::None => 0,
                FontUnderline::Single => 1,
                FontUnderline::Double => 2,
                FontUnderline::SingleAccounting => 0x21,
                FontUnderline::DoubleAccounting => 0x22,
            };
            if code != p[10] {
                p[2] = (p[2] & !4) | (u8::from(code != 0) << 2);
                p[10] = code;
            }
        }
        if let Some(name) = &change.name
            && !font_name_matches(&p, name)
        {
            p.truncate(14);
            p.extend([name.encode_utf16().count() as u8, 1]);
            p.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
        }
        if &p == original {
            return Ok(index);
        }
        if let Some(i) = self.fonts.iter().position(|other| {
            // Excel mirrors bold and underline in grbit, while some
            // producers write only the authoritative weight and uls.
            other[..2] == p[..2]
                && (other[2] ^ p[2]) & !5 == 0
                && other[3..14] == p[3..14]
                && (other[14..] == p[14..]
                    || change
                        .name
                        .as_deref()
                        .is_some_and(|name| font_name_matches(other, name)))
        }) {
            return Ok(logical_font_index(i)?);
        }
        if self.fonts.len() >= 510 {
            return Err(unsupported("the Excel 97-2003 font table is full"));
        }
        let id = logical_font_index(self.fonts.len())?;
        if self.font_references.opaque || self.font_references.used.contains(&id) {
            return Err(unsupported(
                "appending a font could change existing chart, rich or phonetic text",
            ));
        }
        self.new_fonts.extend(stream::record(FONT, &p)?);
        self.fonts.push(p);
        Ok(id)
    }

    fn change(&mut self, old: u16, change: &CellAppearance, number: Option<u16>) -> Result<u16> {
        // Scalar inserts use XF zero for Normal. Materialize its values
        // on a cell XF even if the first stored cell XF is customized.
        let index = old;
        let xf = self
            .formatting
            .extended_format(index)
            .filter(|xf| (index == 0 || xf.is_cell_format()) && !xf.pivot_button())
            .ok_or_else(|| unsupported("cell formatting requires an ordinary cell XF"))?;
        let parent = xf.parent_style_xf_index().unwrap_or(0);
        // Normal stays the parent of a fresh cell XF. Leave its XFExt on
        // the style ([MS-XLS] 2.2.6.1.2.1), including on subsequent edits.
        let extensions = self.formatting.xf_extensions();
        let mut matching = extensions
            .iter()
            .filter(|e| index != 0 && e.xf_index() == index);
        let extension = matching.next();
        if extension.is_some() != xf.has_xf_extension()
            || matching.next().is_some()
            || (parent != 0 && extensions.iter().any(|e| e.xf_index() == parent))
        {
            return Err(unsupported("ambiguous cell or parent XF extension"));
        }
        let mut original = self.xfs[usize::from(index)].clone();
        if old == 0 {
            original[4] &= 3;
            original[5] = 0;
            original[9] &= 3;
        }
        let (mut payload, mut properties) = crate::cell_values::apply_format(
            &original,
            &change.format,
            &self.palette,
            extension,
            |i| {
                self.xfs
                    .get(usize::from(i))
                    .map(|xf| xf[4])
                    .filter(|flags| flags & 4 != 0)
            },
        )?;
        if let Some(id) = number
            && (xf.number_format_id() != id
                || (!xf.applications().applies_number_format()
                    && u16_at(&self.xfs[usize::from(parent)], 2) != id))
        {
            payload[2..4].copy_from_slice(&id.to_le_bytes());
            payload[9] |= 4;
        }
        if extension.is_some() {
            let count = properties.len();
            properties.retain(|p| {
                !matches!(p, crate::ExtProp::TextColor(_) if change.font.color.is_some())
                    && !matches!(p, crate::ExtProp::FontScheme(_) if change.font.name.is_some())
            });
            if count != properties.len() {
                payload[9] |= 8;
                if properties.is_empty() {
                    payload[17] &= !2;
                }
            }
        }
        if change.font != FontChange::default() {
            let base = xf.font_index();
            if !xf.applications().applies_font()
                && u16_at(&self.xfs[usize::from(parent)], 0) != base
            {
                return Err(unsupported("the inherited font and stored font disagree"));
            }
            let id = self.font(base, &change.font)?;
            if id != base {
                payload[..2].copy_from_slice(&id.to_le_bytes());
                payload[9] |= 8;
            }
        }
        let matches_extension = |i: usize| {
            self.formatting
                .xf_extensions()
                .iter()
                .chain(&self.new_extensions)
                .find(|e| usize::from(e.xf_index()) == i)
                .map_or(&[][..], crate::XfExt::properties)
                == properties
        };
        if payload == original && (old == 0 || matches_extension(usize::from(old))) {
            return Ok(old);
        }
        if let Some(i) = self
            .xfs
            .iter()
            .enumerate()
            .position(|(i, other)| *other == payload && matches_extension(i))
        {
            return Ok(i as u16);
        }
        crate::cell_values::check_xf_capacity(self.xfs.len())?;
        self.new_xfs.extend(stream::record(XF, &payload)?);
        let id = self.xfs.len() as u16;
        if !properties.is_empty() {
            self.new_extensions
                .push(crate::XfExt::try_new(id, properties)?);
        }
        self.xfs.push(payload);
        Ok(id)
    }

    #[inline(never)]
    fn publish(self, bytes: &mut Vec<u8>, globals: &Globals) -> Result<()> {
        if !self.new_xfs.is_empty()
            && let Some(crc) = unique(&globals.records, XFCRC_RECORD)?
        {
            bytes[crc.start + 18..crc.start + 20]
                .copy_from_slice(&(self.xfs.len() as u16).to_le_bytes());
            bytes[crc.start + 20..crc.end].copy_from_slice(&checksum(&self.xfs).to_le_bytes());
        }
        if !self.new_extensions.is_empty() {
            let extensions = table(globals, crate::xf_ext::XF_EXT_RECORD_TYPE)?;
            let last = extensions
                .last()
                .ok_or_else(|| unsupported("missing XFExt table"))?;
            if globals.first(XFCRC_RECORD).is_none() || last.end <= self.xf_end {
                return Err(unsupported("missing or misplaced XF checksum"));
            }
            let mut extra = Vec::new();
            for extension in &self.new_extensions {
                crate::writer::biff::write_xf_ext(&mut extra, extension)?;
            }
            stream::splice(bytes, last.end, last.end, &extra)?;
        }
        // Work backwards so each insertion point still denotes its original record boundary.
        for (at, extra) in [
            (self.xf_end, self.new_xfs),
            (self.format_end, self.new_formats),
            (self.font_end, self.new_fonts),
        ] {
            if !extra.is_empty() {
                stream::splice(bytes, at, at, &extra)?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests;

// A FONT name may be stored compressed even when this edit would encode it wide.
fn font_name_matches(bytes: &[u8], name: &str) -> bool {
    let data = &bytes[16..];
    if bytes[15] & 1 == 0 {
        data.iter().copied().map(u16::from).eq(name.encode_utf16())
    } else {
        data.chunks_exact(2)
            .map(|c| u16_at(c, 0))
            .eq(name.encode_utf16())
    }
}

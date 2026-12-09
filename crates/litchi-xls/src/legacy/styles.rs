//! Fonts, number formats, cell formats, named styles and the palette of a
//! pre-BIFF8 stream, translated into the writer's style tables.

use std::collections::HashMap;

use super::{Class, Reading, read_u16, reserve_one};
use crate::error::{Error, Result};
use crate::records::BiffVersion;
use crate::writer::book::{
    Alignment, Border, CellStyle, CellStyleKind, Color, Fill, Font, HAlign, Line, LineStyle,
    Pattern, Script, Styles, Underline, VAlign, Xf,
};
use litchi_core::RGBColor;

/// What one number-format identifier costs the budget: its index entry.
const FORMAT_INDEX_CHARGE: usize = 32;

/// The highest built-in number-format identifier.
const MAX_BUILT_IN_FORMAT_ID: u16 = 81;

/// Whether a workbook may define a number format with `id`: the
/// locale-dependent built-ins and the custom range ([MS-XLS] 2.4.126).
fn is_permitted_format_id(id: u16) -> bool {
    matches!(id, 5..=8 | 23..=26 | 41..=44 | 63..=66 | 164..=392)
}

/// The locale-independent built-in number formats ([MS-XLS] 2.4.126),
/// written as Excel writes them.
const BUILT_IN_FORMATS: [(u16, &str); 28] = [
    (0, "General"),
    (1, "0"),
    (2, "0.00"),
    (3, "#,##0"),
    (4, "#,##0.00"),
    (9, "0%"),
    (10, "0.00%"),
    (11, "0.00E+00"),
    (12, "# ?/?"),
    (13, "# ??/??"),
    (14, "m/d/yy"),
    (15, "d-mmm-yy"),
    (16, "d-mmm"),
    (17, "mmm-yy"),
    (18, "h:mm AM/PM"),
    (19, "h:mm:ss AM/PM"),
    (20, "h:mm"),
    (21, "h:mm:ss"),
    (22, "m/d/yy h:mm"),
    (37, "#,##0 ;(#,##0)"),
    (38, "#,##0 ;[Red](#,##0)"),
    (39, "#,##0.00;(#,##0.00)"),
    (40, "#,##0.00;[Red](#,##0.00)"),
    (45, "mm:ss"),
    (46, "[h]:mm:ss"),
    (47, "mmss.0"),
    (48, "##0.0E+0"),
    (49, "@"),
];

/// The built-in identifier of an Excel 4.0 format `code`, compared with
/// its backslash escapes removed (Excel 4.0 writes `d\-mmm\-yy` for
/// `d-mmm-yy`).
fn built_in_format(code: &str) -> Option<u16> {
    let mut plain = String::with_capacity(code.len());
    let mut characters = code.chars();
    while let Some(character) = characters.next() {
        if character == '\\' {
            if let Some(next) = characters.next() {
                plain.push(next);
            }
        } else {
            plain.push(character);
        }
    }
    if plain.eq_ignore_ascii_case("General") {
        return Some(0);
    }
    BUILT_IN_FORMATS
        .iter()
        .find(|(_, built_in)| *built_in == plain)
        .map(|(id, _)| *id)
}

/// The first number-format identifier an Excel 4.0 format is given; Excel
/// 4.0 numbers its formats by their order instead of by identifier.
const EXCEL4_FIRST_FORMAT_ID: u16 = 164;

/// One cell format as the stream stores it.
struct RawXf {
    /// The offset of the `XF` record.
    offset: usize,
    font: u16,
    number_format: u16,
    style: bool,
    parent: u16,
    locked: bool,
    hidden: bool,
    quote_prefix: bool,
    alignment: Alignment,
    fill: Fill,
    border: Border,
    /// For an Excel 4.0 cell XF, the attributes whose used-attribute flag
    /// is clear, in the flag order: number format, font, alignment, border,
    /// fill, protection.
    inherited: u8,
}

impl RawXf {
    /// Whether an attribute this XF takes from `parent` (its used-attribute
    /// flag is clear) differs from the parent's.
    fn differs_in_inherited(&self, parent: &Self) -> bool {
        [
            self.number_format != parent.number_format,
            self.font != parent.font,
            self.alignment != parent.alignment,
            self.border != parent.border,
            self.fill != parent.fill,
            (self.locked, self.hidden) != (parent.locked, parent.hidden),
        ]
        .iter()
        .enumerate()
        .any(|(bit, differs)| *differs && self.inherited & (1 << bit) != 0)
    }
}

/// The style tables collected from a stream, in record order.
#[derive(Default)]
pub(super) struct StyleTables {
    fonts: Vec<Font>,
    /// Number formats as `(identifier, code)`.
    formats: Vec<(u16, String)>,
    /// For Excel 4.0, the identifier each format ordinal was given.
    excel4_format_ids: Vec<u16>,
    /// For Excel 4.0, the identifier given to each custom code.
    excel4_codes: HashMap<String, u16>,
    /// The position of each identifier in `formats`.
    format_positions: HashMap<u16, usize>,
    xfs: Vec<RawXf>,
    /// Named styles as `(XF index, kind, record offset)`.
    named: Vec<(u16, CellStyleKind, usize)>,
    palette: Option<[RGBColor; 56]>,
}

impl StyleTables {
    /// Read one formatting record; `false` when `kind` is not one.
    pub(super) fn record(
        &mut self,
        reading: &mut Reading,
        kind: u16,
        data: &[u8],
        offset: usize,
    ) -> Result<bool> {
        let biff4 = reading.version == BiffVersion::Biff4;
        match kind {
            0x0031 if !biff4 => self.font(reading, data, offset)?,
            0x0231 if biff4 => self.font(reading, data, offset)?,
            0x041E => self.format(reading, data, offset)?,
            0x00E0 if !biff4 => self.xf(reading, data, offset)?,
            0x0443 if biff4 => self.xf(reading, data, offset)?,
            0x0293 => self.style(reading, data, offset)?,
            0x0092 => self.palette(reading, data, offset),
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// `FONT`: Excel 5.0/95 (0x0031) or Excel 4.0 (0x0231).
    fn font(&mut self, reading: &mut Reading, data: &[u8], offset: usize) -> Result<()> {
        let kind = if reading.version == BiffVersion::Biff4 {
            0x0231
        } else {
            0x0031
        };
        let (Some(height), Some(flags), Some(color)) =
            (read_u16(data, 0), read_u16(data, 2), read_u16(data, 4))
        else {
            reading.malformed(kind, offset);
            return Ok(());
        };
        let mut font = Font {
            height,
            italic: flags & 0x0002 != 0,
            strike: flags & 0x0008 != 0,
            outline: flags & 0x0010 != 0,
            shadow: flags & 0x0020 != 0,
            color: font_color(color),
            ..Font::default()
        };
        let name_at = if reading.version == BiffVersion::Biff4 {
            font.bold = flags & 0x0001 != 0;
            if flags & 0x0004 != 0 {
                font.underline = Underline::Single;
            }
            6
        } else {
            let (Some(weight), Some(script), Some(&underline), Some(&family), Some(&charset)) = (
                read_u16(data, 6),
                read_u16(data, 8),
                data.get(10),
                data.get(11),
                data.get(12),
            ) else {
                reading.malformed(kind, offset);
                return Ok(());
            };
            font.bold = weight >= 600;
            font.script = match script {
                1 => Script::Superscript,
                2 => Script::Subscript,
                _ => Script::Baseline,
            };
            font.underline = match underline {
                0x01 => Underline::Single,
                0x02 => Underline::Double,
                0x21 => Underline::SingleAccounting,
                0x22 => Underline::DoubleAccounting,
                _ => Underline::None,
            };
            // An out-of-range family reads from its low nibble, as the
            // Excel 97-2003 reader and LibreOffice read it.
            font.family = if family <= 5 {
                family
            } else {
                reading.record(Class::FontFamily, offset, u32::from(family));
                match family & 0x0F {
                    nibble @ 1..=5 => nibble,
                    _ => 0,
                }
            };
            font.charset = charset;
            14
        };
        let Some(name) = reading.short_text(data, name_at, offset)? else {
            reading.malformed(kind, offset);
            return Ok(());
        };
        if name.is_empty() {
            reading.record(Class::FontName, offset, 0);
        }
        font.name = name;
        reserve_one(&mut reading.budget, &mut self.fonts, "reading legacy fonts")?;
        self.fonts.push(font);
        Ok(())
    }

    /// `FORMAT` (0x041E). Excel 5.0/95 stores the identifier; Excel 4.0
    /// two unused bytes, and identifies formats by their order.
    fn format(&mut self, reading: &mut Reading, data: &[u8], offset: usize) -> Result<()> {
        let Some(code) = reading.short_text(data, 2, offset)? else {
            reading.malformed(0x041E, offset);
            return Ok(());
        };
        let identifier = if reading.version == BiffVersion::Biff4 {
            // A code that is a built-in format keeps the built-in
            // identifier, and a repeated custom code its first identifier;
            // any other gets a new custom one.
            let known = built_in_format(&code).or_else(|| self.excel4_codes.get(&code).copied());
            let identifier = match known {
                Some(identifier) => identifier,
                None => {
                    let ordinal = u16::try_from(self.excel4_codes.len()).unwrap_or(u16::MAX);
                    EXCEL4_FIRST_FORMAT_ID.saturating_add(ordinal)
                },
            };
            reserve_one(
                &mut reading.budget,
                &mut self.excel4_format_ids,
                "reading legacy number formats",
            )?;
            self.excel4_format_ids.push(identifier);
            if known.is_some() {
                return Ok(());
            }
            reading.budget.charge(code.len() + FORMAT_INDEX_CHARGE)?;
            self.excel4_codes.insert(code.clone(), identifier);
            identifier
        } else {
            let Some(identifier) = read_u16(data, 0) else {
                reading.malformed(0x041E, offset);
                return Ok(());
            };
            let repeated = self.format_positions.get(&identifier).copied();
            if !is_permitted_format_id(identifier) || repeated.is_some() {
                reading.record(Class::FormatIdentifier, offset, u32::from(identifier));
            }
            if let Some(index) = repeated {
                // The later record is kept, as Excel keeps it.
                reading.budget.charge(code.len())?;
                self.formats[index].1 = code;
                return Ok(());
            }
            identifier
        };
        reading.budget.charge(code.len() + FORMAT_INDEX_CHARGE)?;
        reserve_one(
            &mut reading.budget,
            &mut self.formats,
            "reading legacy number formats",
        )?;
        self.format_positions.insert(identifier, self.formats.len());
        self.formats.push((identifier, code));
        Ok(())
    }

    /// `XF`: Excel 5.0/95 (0x00E0, 16 bytes) or Excel 4.0 (0x0443, 12
    /// bytes).
    fn xf(&mut self, reading: &mut Reading, data: &[u8], offset: usize) -> Result<()> {
        let xf = if reading.version == BiffVersion::Biff4 {
            biff4_xf(data, &self.excel4_format_ids, offset)
        } else {
            biff5_xf(data, offset)
        };
        match xf {
            Some(mut xf) => {
                if reading.audit.is_some() && reading.version == BiffVersion::Biff5 && !xf.style {
                    xf.inherited = !(data[7] >> 2) & 0x3f;
                }
                reserve_one(
                    &mut reading.budget,
                    &mut self.xfs,
                    "reading legacy XF records",
                )?;
                self.xfs.push(xf);
            },
            None => reading.malformed(
                if reading.version == BiffVersion::Biff4 {
                    0x0443
                } else {
                    0x00E0
                },
                offset,
            ),
        }
        Ok(())
    }

    /// `STYLE` (0x0293): a built-in style by identifier and outline level,
    /// or a user style by name.
    fn style(&mut self, reading: &mut Reading, data: &[u8], offset: usize) -> Result<()> {
        let Some(raw) = read_u16(data, 0) else {
            reading.malformed(0x0293, offset);
            return Ok(());
        };
        let xf = raw & 0x0FFF;
        let kind = if raw & 0x8000 != 0 {
            let (Some(&id), Some(&level)) = (data.get(2), data.get(3)) else {
                reading.malformed(0x0293, offset);
                return Ok(());
            };
            CellStyleKind::BuiltIn {
                id,
                outline_level: level,
            }
        } else {
            let Some(name) = reading.short_text(data, 2, offset)? else {
                reading.malformed(0x0293, offset);
                return Ok(());
            };
            CellStyleKind::User(name)
        };
        reserve_one(
            &mut reading.budget,
            &mut self.named,
            "reading legacy styles",
        )?;
        self.named.push((xf, kind, offset));
        Ok(())
    }

    /// `PALETTE` (0x0092): the colours from index 8 on, over the default
    /// palette.
    fn palette(&mut self, reading: &mut Reading, data: &[u8], offset: usize) {
        let Some(count) = read_u16(data, 0).map(usize::from) else {
            reading.malformed(0x0092, offset);
            return;
        };
        if count > 56 || data.len() != 2 + count * 4 {
            reading.malformed(0x0092, offset);
            return;
        }
        let mut palette = self.palette.unwrap_or_else(|| {
            crate::palette::DEFAULT_PALETTE
                .map(|color| RGBColor::new(color.red(), color.green(), color.blue()))
        });
        for (slot, entry) in palette.iter_mut().zip(data[2..].chunks_exact(4)) {
            *slot = RGBColor::new(entry[0], entry[1], entry[2]);
        }
        self.palette = Some(palette);
    }

    /// The number of cell formats read.
    pub(super) fn xf_count(&self) -> usize {
        self.xfs.len()
    }

    /// The custom palette, if the stream carried one.
    pub(super) fn custom_palette(&self) -> Option<[RGBColor; 56]> {
        self.palette
    }

    /// The writer's style tables. Cells refer to [`Styles::cell_xfs`] by
    /// the stream's own XF index: every stream XF becomes a cell format at
    /// that index, and every style XF also a named-style format.
    pub(super) fn finish(self, reading: &mut Reading) -> Result<Styles> {
        if let Some(audit) = &mut reading.audit {
            audit.report.fonts = self.fonts.len();
            audit.report.cell_formats = self.xfs.len();
            audit.report.number_formats = self.formats.len();
        }
        let mut styles = Styles::default();
        if !self.fonts.is_empty() {
            styles.fonts = self.fonts;
        }
        styles.number_formats = self.formats;
        if self.xfs.is_empty() {
            return Ok(styles);
        }
        let font_count = styles.fonts.len();
        let format_ids = &self.format_positions;
        let mut style_slot = Vec::new();
        style_slot
            .try_reserve_exact(self.xfs.len())
            .map_err(|_error| Error::Allocation("translating legacy XF records"))?;
        let mut next_style = 0_u32;
        for xf in &self.xfs {
            style_slot.push(xf.style.then(|| {
                let slot = next_style;
                next_style += 1;
                slot
            }));
        }
        let mut fills: HashMap<Fill, u32> = HashMap::new();
        let mut borders: HashMap<Border, u32> = HashMap::new();
        styles.fills.clear();
        styles.borders.clear();
        styles.style_xfs.clear();
        styles.cell_xfs.clear();
        let total = self.xfs.len().saturating_mul(2);
        reading.budget.charge(
            total.saturating_mul(size_of::<Xf>() + size_of::<Fill>() + size_of::<Border>()),
        )?;
        styles
            .cell_xfs
            .try_reserve_exact(self.xfs.len())
            .map_err(|_error| Error::Allocation("translating legacy XF records"))?;
        // An Excel 4.0 cell XF whose clear used-attribute flag names an
        // attribute that differs from its parent style's would show the
        // parent's; the cell XF's own attributes are read instead.
        let mut differing = self.xfs.iter().filter(|xf| {
            xf.inherited != 0
                && self
                    .xfs
                    .get(usize::from(xf.parent))
                    .is_some_and(|parent| xf.differs_in_inherited(parent))
        });
        if let Some(first) = differing.next() {
            let count = 1 + differing.count();
            reading.record(
                Class::UsedAttributeFlags,
                first.offset,
                u32::try_from(count).unwrap_or(u32::MAX),
            );
        }
        for (index, raw) in self.xfs.into_iter().enumerate() {
            let font = match raw.font {
                font @ 0..=3 => usize::from(font),
                font @ 5.. => usize::from(font) - 1,
                4 => font_count,
            };
            let font = if font < font_count {
                u32::try_from(font).unwrap_or(0)
            } else {
                reading.record(Class::FontReference, raw.offset, u32::from(raw.font));
                0
            };
            // A format that is neither built in nor defined renders as
            // General.
            let number_format = if raw.number_format > MAX_BUILT_IN_FORMAT_ID
                && !format_ids.contains_key(&raw.number_format)
            {
                reading.record(
                    Class::NumberFormatReference,
                    raw.offset,
                    u32::from(raw.number_format),
                );
                0
            } else {
                raw.number_format
            };
            let fill = intern(&mut fills, &mut styles.fills, raw.fill);
            let border = intern(&mut borders, &mut styles.borders, raw.border);
            let own_slot = style_slot[index];
            let parent =
                own_slot.or_else(|| style_slot.get(usize::from(raw.parent)).copied().flatten());
            let xf = Xf {
                font,
                number_format,
                fill,
                border,
                alignment: raw.alignment,
                locked: raw.locked,
                hidden: raw.hidden,
                quote_prefix: raw.quote_prefix && !raw.style,
                parent: Some(parent.unwrap_or(0)),
            };
            if own_slot.is_some() {
                styles.style_xfs.push(Xf {
                    parent: None,
                    ..xf.clone()
                });
            }
            styles.cell_xfs.push(xf);
        }
        if styles.style_xfs.is_empty() {
            styles.style_xfs.push(Xf {
                parent: None,
                ..Xf::default()
            });
        }
        if styles.fills.is_empty() {
            styles.fills.push(Fill::default());
        }
        if styles.borders.is_empty() {
            styles.borders.push(Border::default());
        }
        styles.cell_styles.clear();
        for (xf, kind, offset) in self.named {
            match style_slot.get(usize::from(xf)).copied().flatten() {
                Some(slot) => styles.cell_styles.push(CellStyle { xf: slot, kind }),
                None => reading.record(Class::MalformedRecord, offset, 0x0293),
            }
        }
        Ok(styles)
    }
}

fn intern<T: Clone + Eq + std::hash::Hash>(
    index: &mut HashMap<T, u32>,
    table: &mut Vec<T>,
    value: T,
) -> u32 {
    if let Some(&position) = index.get(&value) {
        return position;
    }
    let position = u32::try_from(table.len()).unwrap_or(u32::MAX);
    index.insert(value.clone(), position);
    table.push(value);
    position
}

/// A font colour: an indexed colour, or automatic (0x7FFF and the system
/// colours).
fn font_color(index: u16) -> Color {
    if index < 64 {
        Color::Indexed(index)
    } else {
        Color::Auto
    }
}

/// An Excel 5.0/95 7-bit cell colour index.
fn biff5_color(index: u32) -> Color {
    match index {
        index @ 0..=63 => Color::Indexed(u16::try_from(index).unwrap_or(0)),
        _ => Color::Auto,
    }
}

/// An Excel 4.0 5-bit cell colour index: 0-7 the fixed colours, 8-23 the
/// palette, 24 and 25 the system window colours.
fn biff4_color(index: u32) -> Color {
    match index {
        index @ 0..=23 => Color::Indexed(u16::try_from(index).unwrap_or(0)),
        _ => Color::Auto,
    }
}

fn line_style(code: u32) -> LineStyle {
    match code {
        1 => LineStyle::Thin,
        2 => LineStyle::Medium,
        3 => LineStyle::Dashed,
        4 => LineStyle::Dotted,
        5 => LineStyle::Thick,
        6 => LineStyle::Double,
        7 => LineStyle::Hair,
        _ => LineStyle::None,
    }
}

fn line(style: u32, color: Color) -> Line {
    let style = line_style(style);
    Line {
        style,
        color: if style == LineStyle::None {
            Color::Auto
        } else {
            color
        },
    }
}

fn pattern(code: u32) -> Pattern {
    const PATTERNS: [Pattern; 19] = [
        Pattern::None,
        Pattern::Solid,
        Pattern::MediumGray,
        Pattern::DarkGray,
        Pattern::LightGray,
        Pattern::DarkHorizontal,
        Pattern::DarkVertical,
        Pattern::DarkDown,
        Pattern::DarkUp,
        Pattern::DarkGrid,
        Pattern::DarkTrellis,
        Pattern::LightHorizontal,
        Pattern::LightVertical,
        Pattern::LightDown,
        Pattern::LightUp,
        Pattern::LightGrid,
        Pattern::LightTrellis,
        Pattern::Gray125,
        Pattern::Gray0625,
    ];
    usize::try_from(code)
        .ok()
        .and_then(|code| PATTERNS.get(code).copied())
        .unwrap_or(Pattern::None)
}

fn fill(code: u32, foreground: Color, background: Color) -> Fill {
    let pattern = pattern(code);
    if pattern == Pattern::None {
        Fill::default()
    } else {
        Fill {
            pattern,
            foreground,
            background,
        }
    }
}

fn horizontal(code: u8) -> HAlign {
    match code & 0x07 {
        1 => HAlign::Left,
        2 => HAlign::Center,
        3 => HAlign::Right,
        4 => HAlign::Fill,
        5 => HAlign::Justify,
        6 => HAlign::CenterContinuous,
        7 => HAlign::Distributed,
        _ => HAlign::General,
    }
}

fn vertical(code: u8) -> VAlign {
    match code {
        0 => VAlign::Top,
        1 => VAlign::Center,
        3 => VAlign::Justify,
        4 => VAlign::Distributed,
        _ => VAlign::Bottom,
    }
}

/// The rotation an orientation code stands for: none, stacked, 90 degrees
/// counter-clockwise or 90 degrees clockwise.
fn rotation(orientation: u8) -> u8 {
    match orientation & 0x03 {
        1 => 255,
        2 => 90,
        3 => 180,
        _ => 0,
    }
}

/// The protection, style and parent flags shared by both XF layouts.
fn xf_flags(flags: u16) -> (bool, bool, bool, bool, u16) {
    (
        flags & 0x0001 != 0,
        flags & 0x0002 != 0,
        flags & 0x0004 != 0,
        flags & 0x0008 != 0,
        flags >> 4,
    )
}

/// An Excel 5.0/95 XF: `ifnt`, `ifmt`, flags, alignment, orientation, then
/// the fill and bottom border (32 bits) and the other borders (32 bits).
fn biff5_xf(data: &[u8], offset: usize) -> Option<RawXf> {
    if data.len() != 16 {
        return None;
    }
    let font = read_u16(data, 0)?;
    let number_format = read_u16(data, 2)?;
    let (locked, hidden, style, quote_prefix, parent) = xf_flags(read_u16(data, 4)?);
    let align = data[6];
    let fill_bottom = u32::from_le_bytes([data[8], data[9], data[10], data[11]]);
    let sides = u32::from_le_bytes([data[12], data[13], data[14], data[15]]);
    Some(RawXf {
        offset,
        inherited: 0,
        font,
        number_format,
        style,
        parent,
        locked,
        hidden,
        quote_prefix,
        alignment: Alignment {
            horizontal: horizontal(align),
            vertical: vertical((align >> 4) & 0x07),
            wrap: align & 0x08 != 0,
            rotation: rotation(data[7]),
            ..Alignment::default()
        },
        fill: fill(
            (fill_bottom >> 16) & 0x3F,
            biff5_color(fill_bottom & 0x7F),
            biff5_color((fill_bottom >> 7) & 0x7F),
        ),
        border: Border {
            top: line(sides & 0x07, biff5_color((sides >> 9) & 0x7F)),
            left: line((sides >> 3) & 0x07, biff5_color((sides >> 16) & 0x7F)),
            right: line((sides >> 6) & 0x07, biff5_color((sides >> 23) & 0x7F)),
            bottom: line((fill_bottom >> 22) & 0x07, biff5_color(fill_bottom >> 25)),
            ..Border::default()
        },
    })
}

/// An Excel 4.0 XF: one-byte `ifnt` and format ordinal, flags, alignment
/// with orientation, the used-attribute bits, the fill (16 bits) and one
/// byte per border (top, left, bottom, right).
fn biff4_xf(data: &[u8], format_ids: &[u16], offset: usize) -> Option<RawXf> {
    if data.len() != 12 {
        return None;
    }
    let number_format = format_ids.get(usize::from(data[1])).copied().unwrap_or(0);
    let (locked, hidden, style, quote_prefix, parent) = xf_flags(read_u16(data, 2)?);
    let align = data[4];
    let fill_bits = u32::from(read_u16(data, 6)?);
    let side = |byte: u8| line(u32::from(byte & 0x07), biff4_color(u32::from(byte >> 3)));
    Some(RawXf {
        offset,
        inherited: if style { 0 } else { !(data[5] >> 2) & 0x3F },
        font: u16::from(data[0]),
        number_format,
        style,
        parent,
        locked,
        hidden,
        quote_prefix,
        alignment: Alignment {
            horizontal: horizontal(align),
            vertical: vertical((align >> 4) & 0x03),
            wrap: align & 0x08 != 0,
            rotation: rotation(align >> 6),
            ..Alignment::default()
        },
        fill: fill(
            fill_bits & 0x3F,
            biff4_color((fill_bits >> 6) & 0x1F),
            biff4_color((fill_bits >> 11) & 0x1F),
        ),
        border: Border {
            top: side(data[8]),
            left: side(data[9]),
            bottom: side(data[10]),
            right: side(data[11]),
            ..Border::default()
        },
    })
}

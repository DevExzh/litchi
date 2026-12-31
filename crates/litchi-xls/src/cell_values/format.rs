//! Cell XF formatting for the opened-workbook edit.
//!
//! A cell's appearance is the workbook-global extended format (XF) its
//! record names (`[MS-XLS]` 2.4.353).  A format change reads the cell's
//! effective 20-byte XF payload, updates the requested fields, and
//! reuses an identical XF or authors a new one with the same font, number
//! format and parent style.
//! A derived cell XF keeps extensions for fields the edit leaves alone.

use super::{Error, Result};
use crate::{
    BorderStyle, Color, FillPattern, HorizontalAlignment, Palette, ReadingOrder, VerticalAlignment,
};
use litchi_biff::Records;
use litchi_core::binary;

/// Requested XF field changes for one cell; `None` keeps the current value.
///
/// ```
/// use litchi_xls::cell_values::FormatChange;
/// use litchi_xls::{BorderStyle, HorizontalAlignment};
/// let mut change = FormatChange::default();
/// change.horizontal = Some(HorizontalAlignment::Center);
/// change.border_bottom = Some(BorderStyle::Thin);
/// assert!(!change.is_empty());
/// ```
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct FormatChange {
    /// Whether the cell is locked when its worksheet is protected.
    pub locked: Option<bool>,
    /// Whether the cell's formula is hidden when its worksheet is protected.
    pub formula_hidden: Option<bool>,
    /// Whether the cell XF uses a text prefix (f123Prefix).
    pub quote_prefix: Option<bool>,
    /// Horizontal alignment (`alc`).
    pub horizontal: Option<HorizontalAlignment>,
    /// Vertical alignment (`alcV`).
    pub vertical: Option<VerticalAlignment>,
    /// Text wrapping (`fWrap`).
    pub wrap_text: Option<bool>,
    /// Indent level 0 through 15 (`cIndent`).
    pub indent: Option<u8>,
    /// Shrink-to-fit (`fShrinkToFit`).
    pub shrink_to_fit: Option<bool>,
    /// Text rotation, 0 through 180 or 255 for stacked text.
    pub text_rotation: Option<u8>,
    /// Logical reading order of the text.
    pub reading_order: Option<ReadingOrder>,
    /// Default line for the four outside edges. An explicit side takes precedence.
    pub border_all: Option<BorderStyle>,
    /// Left border line style (`dgLeft`).
    pub border_left: Option<BorderStyle>,
    /// Right border line style (`dgRight`).
    pub border_right: Option<BorderStyle>,
    /// Top border line style (`dgTop`).
    pub border_top: Option<BorderStyle>,
    /// Bottom border line style (`dgBottom`).
    pub border_bottom: Option<BorderStyle>,
    /// Diagonal line. A new line defaults to the downward diagonal.
    pub border_diagonal: Option<BorderStyle>,
    /// Draw the diagonal from bottom left to top right.
    pub diagonal_up: Option<bool>,
    /// Draw the diagonal from top left to bottom right.
    pub diagonal_down: Option<bool>,
    /// Default color for the four outside edges. `Some(None)` restores automatic.
    pub border_color: Option<Option<Color>>,
    /// Left, right, top, bottom and diagonal palette colors, in that order.
    /// `Some(None)` restores automatic. Explicit edges override `border_color`.
    pub border_colors: [Option<Option<Color>>; 5],
    /// Fill pattern (`fls`).
    pub fill_pattern: Option<FillPattern>,
    /// Pattern foreground color; must equal a workbook palette entry.
    pub fill_foreground: Option<Color>,
    /// Without an explicit pattern, make a new or changed fill color solid.
    /// Reassigning the visible color preserves the cell's existing pattern.
    pub solid_on_color_change: bool,
    /// Pattern background color; must equal a workbook palette entry.
    pub fill_background: Option<Color>,
}

impl FormatChange {
    fn edge_color(&self, index: usize) -> Option<Option<Color>> {
        self.border_colors[index].or(if index < 4 { self.border_color } else { None })
    }

    pub(super) fn needs_palette(&self) -> bool {
        self.fill_foreground.is_some()
            || self.fill_background.is_some()
            || self.border_color.flatten().is_some()
            || self.border_colors.iter().any(|c| c.flatten().is_some())
    }

    /// Whether this change names no field.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

const PALETTE: u16 = 0x0092;
const EOF: u16 = 0x000a;
const FIRST_PALETTE_INDEX: u16 = 0x08;
const LAST_PALETTE_INDEX: u16 = 0x3f;
/// System window-text ("automatic") color index.
const AUTOMATIC: u32 = 0x40;
const HAS_XF_EXT: u32 = 1 << 25;
const ATTRIBUTE_ALIGNMENT: u8 = 1 << 4;
const ATTRIBUTE_BORDER: u8 = 1 << 5;
const ATTRIBUTE_PATTERN: u8 = 1 << 6;
const ATTRIBUTE_PROTECTION: u8 = 1 << 7;

/// The workbook palette from the globals' `Palette` record, or the BIFF8
/// default palette.
pub(super) fn workbook_palette(workbook: &[u8]) -> Result<Palette> {
    for item in Records::new(workbook, litchi_biff::Limits::default())? {
        let record = item?;
        match record.kind().get() {
            PALETTE => {
                let mut report = crate::ToleranceReport::default();
                let offset = u32::try_from(record.offset()).unwrap_or(u32::MAX);
                return Palette::parse_tolerant(record.payload(), offset, &mut report);
            },
            EOF => break,
            _ => {},
        }
    }
    Ok(Palette::default())
}

fn palette_index(palette: &Palette, color: Color) -> Result<u32> {
    (FIRST_PALETTE_INDEX..=LAST_PALETTE_INDEX)
        .find(|index| palette.color(*index) == Some(color))
        .map(u32::from)
        .ok_or_else(|| {
            Error::UnsupportedFeature(
                "the fill color is not an entry of the workbook's 56-color palette".into(),
            )
        })
}

fn invalid(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::InvalidValue,
        "set cell format",
        reason,
    )
}

fn set_bits(value: u32, shift: u32, width: u32, field: u32) -> u32 {
    let mask = ((1_u32 << width) - 1) << shift;
    (value & !mask) | ((field << shift) & mask)
}

/// Check the Excel XF limit only after trying to reuse an existing resource.
pub(crate) fn check_xf_capacity(count: usize) -> Result<()> {
    let limit = crate::writer::formatting::MAX_XF_RECORDS_WITH_XFCRC;
    if count >= limit {
        return Err(Error::TooMany {
            collection: "Excel 97-2003 XF records",
            limit,
        });
    }
    Ok(())
}

/// Apply `change` to a 20-byte XF payload and its extension.
pub(crate) fn apply(
    payload: &[u8],
    change: &FormatChange,
    palette: &Palette,
    extension: Option<&crate::XfExt>,
    parent_flags: impl FnOnce(u16) -> Option<u8>,
) -> Result<(Vec<u8>, Vec<crate::ExtProp>)> {
    if payload.len() != 20 {
        return Err(Error::InvalidData(
            "BIFF8 XF payload must be exactly 20 bytes".into(),
        ));
    }
    if change.indent.is_some_and(|indent| indent > 15) {
        return Err(Error::InvalidData(
            "cell indent must be 0 through 15".into(),
        ));
    }
    let mut output = payload.to_vec();
    let mut attributes = output[9];
    if change.locked.is_some() || change.formula_hidden.is_some() {
        let flags = binary::read_u16_le_at(payload, 4)?;
        if flags & 4 != 0 {
            return Err(Error::UnsupportedFeature(
                "cell protection requires a cell XF".into(),
            ));
        }
        let local = attributes & ATTRIBUTE_PROTECTION != 0;
        let parent = parent_flags(flags >> 4).ok_or_else(|| {
            Error::UnsupportedFeature(
                "cell protection refers to a missing or invalid parent style XF".into(),
            )
        })?;
        let effective = crate::number_format::protection_source(
            payload[4],
            local,
            || Some(parent),
            |bits| (bits & 1 != 0, bits & 2 != 0),
        );
        let locked = change.locked.unwrap_or(effective & 1 != 0);
        let hidden = change.formula_hidden.unwrap_or(effective & 2 != 0);
        let protection = u8::from(locked) | (u8::from(hidden) << 1);
        if protection != effective & 3 {
            if binary::read_u32_le_at(payload, 14)? & HAS_XF_EXT != 0 {
                return Err(Error::UnsupportedFeature(
                    "changing protection on an extended XF requires its formatting extension"
                        .into(),
                ));
            }
            output[4] = (payload[4] & !3) | protection;
            attributes |= ATTRIBUTE_PROTECTION;
        }
    }
    if let Some(prefix) = change.quote_prefix {
        output[4] = (output[4] & !8) | (u8::from(prefix) << 3);
    }
    let mut alignment = output[6];
    if let Some(horizontal) = change.horizontal {
        alignment = (alignment & !0x07) | horizontal.code();
    }
    if let Some(wrap) = change.wrap_text {
        alignment = (alignment & !0x08) | (u8::from(wrap) << 3);
    }
    if let Some(vertical) = change.vertical {
        alignment = (alignment & !0x70) | (vertical.code() << 4);
    }
    let mut indent = output[8];
    if let Some(value) = change.indent {
        indent = (indent & !0x0f) | value;
    }
    if let Some(shrink) = change.shrink_to_fit {
        indent = (indent & !0x10) | (u8::from(shrink) << 4);
    }
    if let Some(order) = change.reading_order {
        indent = (indent & 0x3f)
            | match order {
                ReadingOrder::Context => 0,
                ReadingOrder::LeftToRight => 0x40,
                ReadingOrder::RightToLeft => 0x80,
            };
    }
    if let Some(rotation) = change.text_rotation {
        if rotation > 180 && rotation != 255 {
            return Err(invalid("text rotation must be 0..=180 or 255"));
        }
        output[7] = rotation;
    }
    if alignment != output[6] || output[7] != payload[7] || indent != output[8] {
        attributes |= ATTRIBUTE_ALIGNMENT;
    }
    output[6] = alignment;
    output[8] = indent;

    let mut borders = binary::read_u32_le_at(&output, 10)?;
    let mut lower = binary::read_u32_le_at(&output, 14)?;
    let source_borders = borders;
    let source_lower = lower;
    // [MS-XLS] 2.5.20. A diagonal has one shared line and two direction bits.
    let had_diagonal = borders >> 30 != 0 && matches!((lower >> 21) & 15, 1..=13);
    let mut diagonal = change.border_diagonal;
    if diagonal.is_some() || change.diagonal_down.is_some() || change.diagonal_up.is_some() {
        let mut down = change
            .diagonal_down
            .unwrap_or(had_diagonal && borders & (1 << 30) != 0);
        let mut up = change
            .diagonal_up
            .unwrap_or(had_diagonal && borders & (1 << 31) != 0);
        if diagonal == Some(BorderStyle::None) {
            if change.diagonal_up == Some(true) || change.diagonal_down == Some(true) {
                return Err(invalid("a removed diagonal cannot have a direction"));
            }
            down = false;
            up = false;
        } else if !down && !up {
            if diagonal.is_none() {
                diagonal = Some(BorderStyle::None);
            } else if change.diagonal_down.is_none() && change.diagonal_up.is_none() {
                down = true;
            } else {
                return Err(invalid("a diagonal line needs a direction"));
            }
        } else if diagonal.is_none() && !had_diagonal {
            diagonal = Some(BorderStyle::Thin);
        }
        if had_diagonal || down || up {
            borders = set_bits(borders, 30, 2, u32::from(down) | (u32::from(up) << 1));
        } else {
            // Clearing an invisible diagonal must leave its stored bits untouched.
            diagonal = None;
        }
    }
    let edges = [
        (change.border_left.or(change.border_all), 0, 16),
        (change.border_right.or(change.border_all), 4, 23),
        (change.border_top.or(change.border_all), 8, 0),
        (change.border_bottom.or(change.border_all), 12, 7),
        (diagonal, 21, 14),
    ];
    let overrides = extension
        .map(crate::XfExt::border_rgb_colors)
        .unwrap_or_default();
    // Only effective replacements supersede an XFExt color. An aggregate
    // assignment can match some edges exactly and change others.
    let mut applied = *change;
    applied.border_color = None;
    for (index, (style, shift, color_shift)) in edges.into_iter().enumerate() {
        let color = change.edge_color(index);
        if style.is_none() && color.is_none() {
            continue;
        }
        let line = if index == 4 { &mut lower } else { &mut borders };
        let was_drawn = if index == 4 {
            had_diagonal
        } else {
            (*line >> shift) & 15 != 0
        };
        let drawn = if let Some(style) = style {
            *line = set_bits(*line, shift, 4, u32::from(style.code()));
            style != BorderStyle::None
        } else {
            was_drawn
        };
        // Remove both the palette fallback and any XFExt color when a
        // visible line goes away. An already absent edge stays untouched.
        let color = color.or_else(|| (was_drawn && !drawn).then_some(None));
        let word = if index < 2 { &mut borders } else { &mut lower };
        let current = ((*word >> color_shift) & 0x7f) as u16;
        applied.border_colors[index] = color;
        let value = match color {
            Some(Some(_)) if !drawn => {
                return Err(invalid(
                    "a border color requires an existing typed line or a line in the same operation",
                ));
            },
            Some(Some(rgb))
                if was_drawn
                    && overrides[index].or_else(|| palette.color(current)) == Some(rgb) =>
            {
                applied.border_colors[index] = None;
                continue;
            },
            Some(Some(rgb)) => palette_index(palette, rgb).map_err(|_| {
                let key = if change.border_colors[index].is_some() {
                    [
                        "border.left.color",
                        "border.right.color",
                        "border.top.color",
                        "border.bottom.color",
                        "border.diagonal.color",
                    ][index]
                } else {
                    "border.color"
                };
                Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    key,
                    "the border color is outside the workbook palette",
                )
            })?,
            Some(None) if !drawn => 0,
            Some(None) => AUTOMATIC,
            None if drawn && !was_drawn && current == 0 => AUTOMATIC,
            None => continue,
        };
        *word = set_bits(*word, color_shift, 7, value);
    }
    if borders != source_borders || lower != source_lower {
        attributes |= ATTRIBUTE_BORDER;
    }
    let mut fill = binary::read_u16_le_at(&output, 18)?;
    let source_fill = fill;
    let source_pattern = (lower >> 26) & 0x3f;
    if let Some(color) = change.fill_foreground {
        let same = palette.color(fill & 0x7f) == Some(color);
        if change.solid_on_color_change && (!same || source_pattern == 0) {
            applied.fill_pattern.get_or_insert(FillPattern::Solid);
        }
        if !same {
            fill = (fill & !0x007f) | u16::try_from(palette_index(palette, color)?).unwrap_or(0);
        }
    }
    if let Some(color) = change.fill_background
        && palette.color((fill >> 7) & 0x7f) != Some(color)
    {
        fill = (fill & !0x3f80) | (u16::try_from(palette_index(palette, color)?).unwrap_or(0) << 7);
    }
    if let Some(pattern) = applied.fill_pattern {
        lower = set_bits(lower, 26, 6, u32::from(pattern.code()));
    }
    if applied.fill_pattern.is_some_and(|p| p != FillPattern::None) {
        // An unfilled XF can have 0x7f in both slots. Excel requires
        // window text and window background when the pattern becomes active.
        if fill & 0x7f == 0x7f {
            fill = (fill & !0x7f) | 0x40;
        }
        if fill & 0x3f80 == 0x3f80 {
            fill = (fill & !0x3f80) | (0x41 << 7);
        }
    }
    if fill != source_fill || (lower >> 26) & 0x3f != source_pattern {
        attributes |= ATTRIBUTE_PATTERN;
    }
    output[10..14].copy_from_slice(&borders.to_le_bytes());
    output[18..20].copy_from_slice(&fill.to_le_bytes());
    output[9] = attributes;
    output[14..18].copy_from_slice(&lower.to_le_bytes());
    let properties = retained_properties(extension, &applied, &mut output);
    Ok((output, properties))
}

/// Read the extension attached to a cell XF, leaving Normal's extension on
/// the parent style. The flag is in the second border word (MS-XLS 2.4.353).
pub(super) fn extension(workbook: &[u8], index: u16, xf: &[u8]) -> Result<Option<crate::XfExt>> {
    if binary::read_u32_le_at(xf, 14)? & HAS_XF_EXT == 0 {
        return Ok(None);
    }
    for item in Records::new(workbook, litchi_biff::Limits::default())? {
        let record = item?;
        match record.kind().get() {
            EOF => break,
            crate::xf_ext::XF_EXT_RECORD_TYPE
                if binary::read_u16_le_at(record.payload(), 14)? == index =>
            {
                return crate::XfExt::parse(record.payload()).map(Some);
            },
            _ => {},
        }
    }
    Ok(None)
}

pub(super) fn retained_properties(
    extension: Option<&crate::XfExt>,
    change: &FormatChange,
    target: &mut [u8],
) -> Vec<crate::ExtProp> {
    use crate::ExtProp;
    let mut properties = Vec::new();
    if let Some(extension) = extension {
        for property in extension.properties() {
            let replaced = match property {
                ExtProp::FillForegroundColor(_) if change.fill_foreground.is_some() => {
                    ATTRIBUTE_PATTERN
                },
                ExtProp::FillBackgroundColor(_) if change.fill_background.is_some() => {
                    ATTRIBUTE_PATTERN
                },
                ExtProp::FillGradient { .. } if change.fill_pattern.is_some() => ATTRIBUTE_PATTERN,
                ExtProp::Indent(_) if change.indent.is_some() => ATTRIBUTE_ALIGNMENT,
                ExtProp::BorderLeftColor(_) if change.edge_color(0).is_some() => ATTRIBUTE_BORDER,
                ExtProp::BorderRightColor(_) if change.edge_color(1).is_some() => ATTRIBUTE_BORDER,
                ExtProp::BorderTopColor(_) if change.edge_color(2).is_some() => ATTRIBUTE_BORDER,
                ExtProp::BorderBottomColor(_) if change.edge_color(3).is_some() => ATTRIBUTE_BORDER,
                ExtProp::BorderDiagonalColor(_) if change.edge_color(4).is_some() => {
                    ATTRIBUTE_BORDER
                },
                _ => 0,
            };
            // The indexed fallback may already equal the requested color.
            target[9] |= replaced;
            if replaced == 0 {
                properties.push(property.clone());
            }
        }
    }
    if properties.is_empty() {
        target[17] &= !0x02;
    }
    properties
}

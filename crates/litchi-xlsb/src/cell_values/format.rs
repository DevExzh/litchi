//! Partial cell-format changes for package-owned cell-value edits.
//!
//! A [`Format`] names only the attributes it changes. Applying it to a cell
//! starts from the cell's current `BrtXF` and its font, fill and border
//! records, patches the named fields in copies of those records, and interns
//! the results in the styles part (an equal existing record is reused). Every
//! attribute a format does not name keeps its exact bytes, including the
//! parent cell style, protection and gradient or theme-colored resources the
//! change does not touch. A new font name clears the font family, charset and
//! theme scheme of the old one.
//!
//! [`super::structure::AuthoredStyle`] remains the complete-style input for
//! newly authored cells; a `Format` is the partial change of an existing or
//! virtual (blank) cell, and shares the same record encoders.

#![deny(
    clippy::cast_lossless,
    clippy::cast_possible_truncation,
    clippy::cast_possible_wrap,
    clippy::cast_precision_loss,
    clippy::cast_sign_loss,
    clippy::checked_conversions,
    clippy::expect_used,
    clippy::float_cmp,
    clippy::let_underscore_must_use,
    clippy::unnecessary_unwrap,
    reason = "format edits use checked BIFF12 indexes and field widths"
)]

use crate::package::error::{Error, Result};
use crate::raw::{Encoder, kind};
use crate::styles::{BorderStyle, HorizontalAlignment, VerticalAlignment};
use litchi_core::edit::RefusalKind;

/// One border side as a format sets it: a line style and an optional direct
/// ARGB color (`None` is the automatic color).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BorderLine {
    /// The line style; [`BorderStyle::None`] removes the line.
    pub style: BorderStyle,
    /// The direct ARGB color, or `None` for the automatic color.
    pub color: Option<u32>,
}

/// A partial change of a cell's formatting.
///
/// `None` leaves an attribute unchanged. Colors are direct ARGB values
/// (`0xAARRGGBB`); `Some(None)` on a color, fill or border side resets it to
/// the automatic color, no solid fill or no line.
///
/// ```
/// use litchi_xlsb::cell_values::Format;
///
/// let mut format = Format::default();
/// format.bold = Some(true);
/// format.fill = Some(Some(0xFF1F_4E79));
/// format.number_format = Some("0.00%".to_owned());
/// assert!(!format.is_empty());
/// ```
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct Format {
    /// Bold weight.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Strikethrough.
    pub strike: Option<bool>,
    /// Single underline (`true`) or none (`false`).
    pub underline: Option<bool>,
    /// Font size in points, stored in twentieths of a point (1–409 pt).
    pub font_size: Option<f64>,
    /// Font name (1–31 UTF-16 units).
    pub font_name: Option<String>,
    /// Font color: direct ARGB, or `Some(None)` for automatic.
    pub font_color: Option<Option<u32>>,
    /// Baseline (0), superscript (1) or subscript (2).
    pub script: Option<u16>,
    /// Whether sheet protection locks the cell.
    pub locked: Option<bool>,
    /// Foreground color. A color alone creates a solid fill unless a pattern exists.
    /// On a patterned cell, `Some(None)` resets the foreground to automatic
    /// and preserves the pattern and background.
    pub fill: Option<Option<u32>>,
    /// BIFF12 pattern (0–18), or `Some(None)` to remove the pattern.
    /// Repeating the current pattern preserves unspecified colors.
    pub fill_pattern: Option<Option<u32>>,
    /// Pattern background color, or `Some(None)` for automatic.
    pub fill_bg: Option<Option<u32>>,
    /// Top border line, or `Some(None)` for no line.
    pub border_top: Option<Option<BorderLine>>,
    /// Bottom border line, or `Some(None)` for no line.
    pub border_bottom: Option<Option<BorderLine>>,
    /// Left border line, or `Some(None)` for no line.
    pub border_left: Option<Option<BorderLine>>,
    /// Right border line, or `Some(None)` for no line.
    pub border_right: Option<Option<BorderLine>>,
    /// Diagonal line style. Removing the line clears both directions.
    pub diagonal: Option<BorderStyle>,
    /// Diagonal line color, or `Some(None)` for automatic.
    pub diagonal_color: Option<Option<u32>>,
    /// Diagonal from lower left to upper right.
    pub diagonal_up: Option<bool>,
    /// Diagonal from upper left to lower right.
    pub diagonal_down: Option<bool>,
    /// Number-format code (1–255 UTF-16 units). Built-in codes such as
    /// `General` or `0.00` select their built-in identifier.
    pub number_format: Option<String>,
    /// Horizontal alignment.
    pub horizontal: Option<HorizontalAlignment>,
    /// Vertical alignment.
    pub vertical: Option<VerticalAlignment>,
    /// Text wrapping.
    pub wrap_text: Option<bool>,
    /// Text rotation: 0–180 degrees, or 255 for vertical text.
    pub rotation: Option<u8>,
    /// Indent level (0–250).
    pub indent: Option<u8>,
    /// Shrink to fit.
    pub shrink_to_fit: Option<bool>,
    /// Reading order: 0 context, 1 left-to-right, 2 right-to-left.
    pub reading_order: Option<u8>,
}

impl Format {
    /// Whether the format changes nothing.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    fn changes_font(&self) -> bool {
        self.bold.is_some()
            || self.italic.is_some()
            || self.strike.is_some()
            || self.underline.is_some()
            || self.font_size.is_some()
            || self.font_name.is_some()
            || self.font_color.is_some()
            || self.script.is_some()
    }

    pub(super) fn validate_run(&self) -> Result<()> {
        self.validate()?;
        if self.changes_border()
            || self.changes_alignment()
            || self.fill.is_some()
            || self.fill_bg.is_some()
            || self.fill_pattern.is_some()
            || self.locked.is_some()
            || self.number_format.is_some()
        {
            return Err(Error::InvalidFormat(
                "a rich-text run accepts only font attributes",
            ));
        }
        Ok(())
    }

    fn changes_border(&self) -> bool {
        self.border_top.is_some()
            || self.border_bottom.is_some()
            || self.border_left.is_some()
            || self.border_right.is_some()
            || self.changes_diagonal()
    }

    fn changes_diagonal(&self) -> bool {
        self.diagonal.is_some()
            || self.diagonal_color.is_some()
            || self.diagonal_up.is_some()
            || self.diagonal_down.is_some()
    }

    fn changes_alignment(&self) -> bool {
        self.horizontal.is_some()
            || self.vertical.is_some()
            || self.wrap_text.is_some()
            || self.rotation.is_some()
            || self.indent.is_some()
            || self.shrink_to_fit.is_some()
            || self.reading_order.is_some()
    }

    /// Check every value against its BIFF12 field before anything is staged.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidFormat`] naming the first value outside its
    /// field.
    pub fn validate(&self) -> Result<()> {
        if self.script.is_some_and(|script| script > 2) {
            return Err(Error::InvalidFormat("font script must be 0, 1 or 2"));
        }
        if self
            .fill_pattern
            .flatten()
            .is_some_and(|pattern| pattern > 18)
        {
            return Err(Error::InvalidFormat("fill pattern must be 0..=18"));
        }
        if self.fill_pattern == Some(None)
            && (self.fill.flatten().is_some() || self.fill_bg.flatten().is_some())
        {
            return Err(Error::InvalidFormat(
                "fill colors cannot accompany a null fill pattern",
            ));
        }
        if let Some(size) = self.font_size {
            font_height(size)?;
        }
        if let Some(name) = &self.font_name {
            let units = name.encode_utf16().count();
            if !(1..=31).contains(&units) || name.contains('\0') {
                return Err(Error::InvalidFormat(
                    "a font name must hold 1..=31 UTF-16 units and no NUL",
                ));
            }
        }
        if let Some(code) = &self.number_format {
            validate_number_format(code)?;
        }
        if self
            .rotation
            .is_some_and(|value| value > 180 && value != 255)
        {
            return Err(Error::InvalidFormat("text rotation must be 0..=180 or 255"));
        }
        if self.indent.is_some_and(|value| value > 250) {
            return Err(Error::InvalidFormat("indent must be 0..=250"));
        }
        if self.reading_order.is_some_and(|value| value > 2) {
            return Err(Error::InvalidFormat("reading order must be 0, 1 or 2"));
        }
        Ok(())
    }
}

/// The typefaces of the workbook theme, read when an edit first needs them.
#[derive(Clone, Debug, Default)]
pub(crate) struct ThemeFonts(std::sync::OnceLock<[Option<String>; 4]>);

impl ThemeFonts {
    fn get(&self, package: &litchi_opc::OpcPackage) -> Result<&[Option<String>; 4]> {
        if let Some(fonts) = self.0.get() {
            return Ok(fonts);
        }
        let fonts = crate::theme::direct::fields(package)?.fonts;
        Ok(self.0.get_or_init(|| fonts))
    }
}

/// The workbook package of a style edit, which has the theme, its limits and
/// the theme fonts that the edit has read.
type Base<'a> = (
    &'a litchi_opc::OpcPackage,
    crate::raw::Limits,
    &'a ThemeFonts,
);

/// `BrtXF` field offsets (MS-XLSB 2.4.812).
const XF_LEN: usize = 16;
const XF_NUMBER_FORMAT: usize = 2;
const XF_FONT: usize = 4;
const XF_FILL: usize = 6;
const XF_BORDER: usize = 8;
const XF_ROTATION: usize = 10;
const XF_INDENT: usize = 11;
const XF_ALIGNMENT: usize = 12;
const XF_PROPERTIES: usize = 13;
const XF_APPLIED: usize = 14;

/// `xfGrbitAtr` bits: the attribute groups a cell format sets itself.
const APPLY_NUMBER_FORMAT: u8 = 0x01;
const APPLY_FONT: u8 = 0x02;
const APPLY_ALIGNMENT: u8 = 0x04;
const APPLY_BORDER: u8 = 0x08;
const APPLY_FILL: u8 = 0x10;
const APPLY_PROTECTION: u8 = 0x20;

/// `BrtFont` field offsets (MS-XLSB 2.4.661).
const FONT_NAME: usize = 21;
const FONT_COLOR: usize = 12;
/// The family byte, followed by the character set.
const FONT_FAMILY: usize = 9;
const FONT_SCHEME: usize = 20;

/// `BrtBorder` side offsets (MS-XLSB 2.4.43): top, bottom, left, right.
const BORDER_LEN: usize = 51;

fn font_height(points: f64) -> Result<u16> {
    let twips = (points * 20.0).round();
    if !points.is_finite() || !(20.0..=8180.0).contains(&twips) {
        return Err(Error::InvalidFormat("a font size must be 1..=409 points"));
    }
    #[allow(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "`twips` is an integral value in 20..=8180"
    )]
    let height = twips as u16;
    Ok(height)
}

fn color_bytes(color: Option<u32>) -> [u8; 8] {
    match color {
        Some(argb) => {
            let [alpha, red, green, blue] = argb.to_be_bytes();
            // fValidRGB = 1, xColorType = 2 (direct RGB).
            [0x05, 0, 0, 0, red, green, blue, alpha]
        },
        None => [0; 8],
    }
}

fn field<'a>(
    payload: &'a mut [u8],
    range: std::ops::Range<usize>,
    _what: &str,
) -> Result<&'a mut [u8]> {
    payload
        .get_mut(range)
        .ok_or(Error::InvalidFormat("record is truncated"))
}

fn read_index(payload: &[u8], offset: usize) -> Result<usize> {
    let bytes = payload
        .get(offset..offset + 2)
        .ok_or(Error::InvalidFormat("BrtXF record is truncated"))?;
    Ok(usize::from(u16::from_le_bytes([bytes[0], bytes[1]])))
}

fn cell_xfs(styles: &[u8], old: u32, limits: crate::raw::Limits) -> Result<(Vec<Vec<u8>>, usize)> {
    let xfs = super::resources::collection(
        styles,
        kind::BEGIN_CELL_XFS,
        kind::END_CELL_XFS,
        kind::XF,
        limits,
    )?;
    let old_index = usize::try_from(old)
        .map_err(|_error| Error::InvalidFormat("cell XF index exceeds this platform"))?;
    let xf = xfs
        .get(old_index)
        .ok_or(Error::InvalidFormat("cell XF is not in the styles part"))?;
    if xf.len() < XF_LEN {
        return Err(Error::InvalidFormat("BrtXF record is truncated"));
    }
    Ok((xfs, old_index))
}

pub(super) fn cell_font(styles: &[u8], style: u32, limits: crate::raw::Limits) -> Result<usize> {
    let (xfs, index) = cell_xfs(styles, style, limits)?;
    read_index(&xfs[index], XF_FONT)
}

fn fonts(styles: &[u8], limits: crate::raw::Limits) -> Result<Vec<Vec<u8>>> {
    super::resources::collection(
        styles,
        kind::BEGIN_FONTS,
        kind::END_FONTS,
        kind::FONT,
        limits,
    )
}

/// The index of `font`, which replaces the one at `index`. A font that is
/// still equal keeps its index, also if an earlier font is equal too.
fn font_index(
    styles: &mut Vec<u8>,
    fonts: &[Vec<u8>],
    index: usize,
    font: &[u8],
    limits: crate::raw::Limits,
) -> Result<u16> {
    if fonts[index] == font {
        return u16::try_from(index)
            .map_err(|_error| Error::InvalidFormat("font index exceeds u16"));
    }
    super::resources::intern_payload(
        styles,
        kind::BEGIN_FONTS,
        kind::END_FONTS,
        kind::FONT,
        font,
        limits,
    )
}

pub(super) fn restyle_font(
    styles: &mut Vec<u8>,
    old_font: usize,
    format: &Format,
    base: Base<'_>,
) -> Result<u16> {
    let fonts = fonts(styles, base.1)?;
    let old = fonts
        .get(old_font)
        .ok_or(Error::InvalidFormat("missing font record"))?;
    let mut font = old.clone();
    patch_font(&mut font, format, base)?;
    font_index(styles, &fonts, old_font, &font, base.1)
}

fn patch_font(font: &mut Vec<u8>, format: &Format, base: Base<'_>) -> Result<()> {
    if font.len() < FONT_NAME {
        return Err(Error::InvalidFormat("BrtFont record is truncated"));
    }
    if let Some(size) = format.font_size {
        field(font, 0..2, "BrtFont")?.copy_from_slice(&font_height(size)?.to_le_bytes());
    }
    let mut flags = u16::from_le_bytes([font[2], font[3]]);
    if let Some(italic) = format.italic {
        flags = if italic {
            flags | 0x0002
        } else {
            flags & !0x0002
        };
    }
    if let Some(strike) = format.strike {
        flags = if strike {
            flags | 0x0008
        } else {
            flags & !0x0008
        };
    }
    field(font, 2..4, "BrtFont")?.copy_from_slice(&flags.to_le_bytes());
    if let Some(bold) = format.bold
        && (u16::from_le_bytes([font[4], font[5]]) >= 0x02BC) != bold
    {
        let weight: u16 = if bold { 0x02BC } else { 0x0190 };
        field(font, 4..6, "BrtFont")?.copy_from_slice(&weight.to_le_bytes());
    }
    if let Some(underline) = format.underline {
        field(font, 8..9, "BrtFont")?[0] = u8::from(underline);
    }
    if let Some(script) = format.script {
        font[6..8].copy_from_slice(&script.to_le_bytes());
    }
    if let Some(color) = format.font_color {
        patch_color(&mut font[FONT_COLOR..FONT_COLOR + 8], color);
    }
    if let Some(name) = &format.font_name {
        let old = font.split_off(FONT_NAME);
        Encoder::new(&mut *font, base.1).write_wide_string(name)?;
        if font[FONT_NAME..] != old || hidden_by_theme(name, font[FONT_SCHEME], base)? {
            // The family, character set and theme scheme describe the old
            // typeface. With a scheme, Excel shows the theme font instead.
            font[FONT_FAMILY..FONT_FAMILY + 2].fill(0);
            font[FONT_SCHEME] = 0;
        }
    }
    Ok(())
}

/// Whether Excel shows another typeface than `name` for a font of the theme
/// `scheme`. East Asian versions of Excel store a localized name, which the
/// theme does not state.
fn hidden_by_theme(name: &str, scheme: u8, base: Base<'_>) -> Result<bool> {
    let first = match scheme {
        1 => 0,
        2 => 2,
        _ => return Ok(false),
    };
    if !name.is_ascii() {
        return Ok(false);
    }
    let fonts = base.2.get(base.0)?;
    let [latin, east_asian] = [&fonts[first], &fonts[first + 1]];
    Ok(latin.as_deref().is_some_and(|latin| latin != name) && east_asian.as_deref() != Some(name))
}

/// Give the fonts of a theme scheme that show a typeface of `before` the one
/// that `after` states in its place. The order is that of the theme's
/// typefaces: headings, then body, each with its East Asian typeface.
pub(crate) fn rename_theme_fonts(
    styles: &[u8],
    before: &[Option<String>; 4],
    after: &[Option<String>; 4],
    limits: crate::raw::Limits,
) -> Result<Vec<u8>> {
    let mut out = Vec::with_capacity(styles.len());
    let mut copied = 0;
    let mut fonts = false;
    let mut records = crate::raw::Records::new(styles, limits);
    while let Some(record) = records.step() {
        let record = record?;
        match record.kind() {
            kind::BEGIN_FONTS => fonts = true,
            kind::END_FONTS => fonts = false,
            kind::FONT if fonts => {
                let font = record.payload();
                let first = match font.get(FONT_SCHEME) {
                    Some(1) => 0,
                    Some(2) => 2,
                    _ => continue,
                };
                for slot in first..first + 2 {
                    let (Some(old), Some(new)) = (&before[slot], &after[slot]) else {
                        continue;
                    };
                    let mut name = Vec::new();
                    Encoder::new(&mut name, limits).write_wide_string(old)?;
                    if old == new || old.is_empty() || new.is_empty() || font[FONT_NAME..] != name {
                        continue;
                    }
                    let mut font = font[..FONT_NAME].to_vec();
                    font[FONT_FAMILY..FONT_FAMILY + 2].fill(0);
                    Encoder::new(&mut font, limits).write_wide_string(new)?;
                    out.extend_from_slice(&styles[copied..record.offset()]);
                    out.extend(crate::part_edit::record_with_limits(
                        kind::FONT,
                        &font,
                        limits,
                    )?);
                    copied = records.offset();
                    break;
                }
            },
            _ => {},
        }
    }
    out.extend_from_slice(&styles[copied..]);
    Ok(out)
}

/// The font of a rich-text run with the attributes `change` states. `cell`
/// is the font of the cell, which has the other attributes, and `run` the
/// font of the run that is replaced. What a run cannot state, such as a theme
/// color or a double underline, stays as in `run`, so repeating what `run`
/// reports gives `run` again.
pub(super) fn run_font(
    styles: &mut Vec<u8>,
    cell: usize,
    run: Option<usize>,
    change: &Format,
    base: Base<'_>,
) -> Result<u16> {
    let fonts = fonts(styles, base.1)?;
    let source = fonts.get(cell).filter(|font| font.len() >= FONT_NAME);
    let index = run.unwrap_or(cell);
    let old = fonts.get(index).filter(|font| font.len() >= FONT_NAME);
    let (Some(source), Some(old)) = (source, old) else {
        return Err(Error::InvalidFormat("missing font record"));
    };
    let mut font = old.clone();
    let named = change.font_name.is_some();
    for (kept, bytes) in [
        (change.font_size.is_some(), 0..2),
        (change.italic.is_some() && change.strike.is_some(), 2..4),
        (change.bold.is_some(), 4..6),
        // A run reports a baseline and a color only if they are not the
        // default. Color type 2 with a valid value is a direct color.
        (change.script.is_some() || old[6..8] == [0; 2], 6..8),
        (change.underline.is_some(), 8..9),
        (named, FONT_FAMILY..FONT_FAMILY + 2),
        (
            change.font_color.is_some() || old[FONT_COLOR] != 5,
            FONT_COLOR..FONT_COLOR + 8,
        ),
        (named, FONT_SCHEME..FONT_NAME),
    ] {
        if !kept {
            font[bytes.clone()].copy_from_slice(&source[bytes]);
        }
    }
    if !named {
        font.truncate(FONT_NAME);
        font.extend_from_slice(&source[FONT_NAME..]);
    }
    // Nonzero is any underline, and a run states only its presence.
    let underlined = change.underline == Some(true) && old[8] != 0;
    let kept = font[8];
    patch_font(&mut font, change, base)?;
    if underlined {
        font[8] = kept;
    }
    font_index(styles, &fonts, index, &font, base.1)
}

// Direct colors can carry an ignored index byte. Preserve it on equal writes.
fn patch_color(bytes: &mut [u8], color: Option<u32>) {
    let encoded = color_bytes(color);
    if bytes[0] != encoded[0] || bytes[2..] != encoded[2..] {
        bytes.copy_from_slice(&encoded);
    }
}

fn patch_fill(fill: &mut Vec<u8>, format: &Format) -> Result<()> {
    let pattern = litchi_core::binary::read_u32_le_at(fill, 0)?;
    let patterned = (2..=18).contains(&pattern);
    if !patterned && format.fill_pattern.is_none() && format.fill_bg.flatten().is_some() {
        return Err(Error::refused(
            RefusalKind::UnsupportedProperty,
            "set_format",
            "fillBg requires a non-solid pattern or an explicit fillPattern",
        ));
    }
    let replacement = format.fill_pattern.flatten().or_else(|| {
        format
            .fill
            .filter(|_| !patterned)
            .map(|fg| u32::from(fg.is_some()))
    });
    if let Some(new) = replacement
        && new != pattern
    {
        *fill = crate::writer::StylesWriter::encode_fill_payload(&crate::styles::Fill {
            pattern_type: new,
            fg_color: format.fill.flatten(),
            bg_color: format.fill_bg.flatten(),
        })?;
    } else if pattern != 0x28 {
        if format.fill_pattern == Some(None) {
            fill[..4].fill(0);
        }
        for (range, color) in [(4..12, format.fill), (12..20, format.fill_bg)] {
            if let Some(color) = color {
                let bytes = field(fill, range, "BrtFill")?;
                // Excel can set fValidRGB on an automatic color. Preserve
                // that encoding if there is no tint to clear.
                let automatic = bytes[0] >> 1 == 0 && bytes[2..4] == [0, 0];
                // Only a direct RGB color is authored on a no-pattern fill.
                let unused = pattern == 0 && bytes[0] != 0x05;
                if color.is_some() || (!automatic && !unused) {
                    patch_color(bytes, color);
                }
            }
        }
    }
    Ok(())
}

fn patch_border(border: &mut [u8], format: &Format) -> Result<()> {
    if border.len() < BORDER_LEN {
        return Err(Error::InvalidFormat("BrtBorder record is truncated"));
    }
    if format.changes_diagonal() {
        if let Some(style) = format.diagonal {
            if style == BorderStyle::None {
                border[0] &= !3;
                if border[41] != 0 {
                    border[41..51].fill(0);
                }
            } else {
                border[41] = super::resources::border_style_bits(style);
            }
        }
        for (flag, set) in [(1, format.diagonal_down), (2, format.diagonal_up)] {
            if let Some(set) = set {
                border[0] = (border[0] & !flag) | (u8::from(set) * flag);
            }
        }
        if border[41] == 0 && (border[0] & 3 != 0 || format.diagonal_color.flatten().is_some()) {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "set_format",
                "a diagonal color or direction requires a diagonal line",
            ));
        }
        if let Some(color) = format.diagonal_color
            && border[41] != 0
        {
            patch_color(&mut border[43..51], color);
        }
    }
    for (offset, change) in [
        (1, format.border_top),
        (11, format.border_bottom),
        (21, format.border_left),
        (31, format.border_right),
    ] {
        let Some(line) = change else {
            continue;
        };
        let side = field(border, offset..offset + 10, "BrtBorder")?;
        match line {
            Some(line) if line.style != BorderStyle::None => {
                side[0] = super::resources::border_style_bits(line.style);
                side[1] = 0;
                side[2..10].copy_from_slice(&color_bytes(line.color));
            },
            // An absent side may already carry Excel's automatic color.
            _ if side[0] != 0 => side.fill(0),
            _ => {},
        }
    }
    Ok(())
}

fn patch_alignment(xf: &mut [u8], format: &Format) -> Result<()> {
    if let Some(rotation) = format.rotation {
        field(xf, XF_ROTATION..XF_ROTATION + 1, "BrtXF")?[0] = rotation;
    }
    if let Some(indent) = format.indent {
        field(xf, XF_INDENT..XF_INDENT + 1, "BrtXF")?[0] = indent;
    }
    let mut alignment = xf[XF_ALIGNMENT];
    if let Some(horizontal) = format.horizontal {
        alignment = (alignment & !0x07) | super::resources::horizontal_bits(horizontal);
    }
    if let Some(vertical) = format.vertical {
        alignment = (alignment & !0x38) | (super::resources::vertical_bits(vertical) << 3);
    }
    if let Some(wrap) = format.wrap_text {
        alignment = if wrap {
            alignment | 0x40
        } else {
            alignment & !0x40
        };
    }
    xf[XF_ALIGNMENT] = alignment;
    let mut properties = xf[XF_PROPERTIES];
    if let Some(shrink) = format.shrink_to_fit {
        properties = if shrink {
            properties | 0x01
        } else {
            properties & !0x01
        };
    }
    if let Some(order) = format.reading_order {
        properties = (properties & !0x0C) | (order << 2);
    }
    xf[XF_PROPERTIES] = properties;
    Ok(())
}

/// Built-in number-format identifier of `code`, when it is one.
fn builtin_number_format(code: &str) -> Option<u16> {
    crate::styles::Table::default()
        .num_fmts
        .into_iter()
        .filter(|(_, builtin)| builtin == code)
        .filter_map(|(id, _)| u16::try_from(id).ok())
        .min()
}

// A producer may use a custom ID for a built-in spelling, or two
// different IDs for the same code. Keep the cell's original binding.
fn current_code(styles: &[u8], id: u16, code: &str, limits: crate::raw::Limits) -> Result<bool> {
    if id != 0 {
        for record in crate::raw::Records::new(styles, limits) {
            let record = record?;
            match record.kind() {
                kind::END_FMTS | kind::BEGIN_FONTS => break,
                kind::FMT if record.payload().starts_with(&id.to_le_bytes()) => {
                    return Ok(crate::styles::parse_num_fmt(record.payload(), limits)
                        .is_ok_and(|(_, held)| held == code));
                },
                _ => {},
            }
        }
    }
    Ok(false)
}

/// Validate an Excel number format before assigning it to a cell or column.
///
/// # Errors
///
/// Returns an error for a code outside 1–255 UTF-16 units or with malformed
/// literals, brackets, character operands or sections.
pub fn validate_number_format(code: &str) -> Result<()> {
    if !(1..=255).contains(&code.encode_utf16().count()) {
        return Err(Error::InvalidFormat(
            "a number format must hold 1..=255 UTF-16 units",
        ));
    }
    if !litchi_core::xml::is_xml_text(code) {
        return Err(Error::InvalidFormat("invalid character in number format"));
    }
    let mut chars = code.chars();
    let mut sections = 1;
    while let Some(ch) = chars.next() {
        match ch {
            '"' if !chars.by_ref().any(|c| c == '"') => {
                return Err(Error::InvalidFormat("unclosed number format literal"));
            },
            '\\' | '_' | '*' if chars.next().is_none() => {
                return Err(Error::InvalidFormat(
                    "missing number format character operand",
                ));
            },
            '[' => {
                let Some((body, rest)) = chars.as_str().split_once(']') else {
                    return Err(Error::InvalidFormat("unclosed number format bracket"));
                };
                if body.is_empty() || body.contains(['[', '"', ';']) {
                    return Err(Error::InvalidFormat("invalid number format bracket"));
                }
                chars = rest.chars();
            },
            ']' => {
                return Err(Error::InvalidFormat("unmatched number format bracket"));
            },
            ';' if sections == 4 => {
                return Err(Error::InvalidFormat("number format exceeds four sections"));
            },
            ';' => sections += 1,
            _ => {},
        }
    }
    Ok(())
}

/// Apply a validated number format to the existing column XF.
pub(crate) fn column_number_format(
    styles: &mut Vec<u8>,
    old: u32,
    code: &str,
    base: Base<'_>,
) -> Result<u32> {
    let format = Format {
        number_format: Some(code.to_owned()),
        ..Format::default()
    };
    format.validate()?;
    crate::writer::StylesWriter::supply_defaults(styles, base.1)?;

    restyle(styles, old, &format, base)
}

/// Apply `format` to the cell XF `old` of the styles stream `styles`,
/// interning every changed record. Returns the resulting XF index.
pub(super) fn restyle(
    styles: &mut Vec<u8>,
    old: u32,
    format: &Format,
    base: Base<'_>,
) -> Result<u32> {
    let limits = base.1;
    let (xfs, old_index) = cell_xfs(styles, old, limits)?;
    let mut xf = xfs[old_index].clone();
    let mut applied = 0_u8;
    if format.changes_font() {
        let old_font = read_index(&xf, XF_FONT)?;
        let index = restyle_font(styles, old_font, format, base)?;
        if usize::from(index) != old_font {
            xf[XF_FONT..XF_FONT + 2].copy_from_slice(&index.to_le_bytes());
            applied |= APPLY_FONT;
        }
    }
    if format.fill.is_some() || format.fill_pattern.is_some() || format.fill_bg.is_some() {
        let fills = super::resources::collection(
            styles,
            kind::BEGIN_FILLS,
            kind::END_FILLS,
            kind::FILL,
            limits,
        )?;
        let old_fill = read_index(&xf, XF_FILL)?;
        let mut payload = fills
            .get(old_fill)
            .cloned()
            .ok_or(Error::InvalidFormat("the cell XF names a missing fill"))?;
        patch_fill(&mut payload, format)?;
        if payload != fills[old_fill] {
            let index = super::resources::intern_payload(
                styles,
                kind::BEGIN_FILLS,
                kind::END_FILLS,
                kind::FILL,
                &payload,
                limits,
            )?;
            xf[XF_FILL..XF_FILL + 2].copy_from_slice(&index.to_le_bytes());
            applied |= APPLY_FILL;
        }
    }
    if format.changes_border() {
        let borders = super::resources::collection(
            styles,
            kind::BEGIN_BORDERS,
            kind::END_BORDERS,
            kind::BORDER,
            limits,
        )?;
        let old_border = read_index(&xf, XF_BORDER)?;
        let mut border = borders
            .get(old_border)
            .cloned()
            .ok_or(Error::InvalidFormat("the cell XF names a missing border"))?;
        patch_border(&mut border, format)?;
        if border != borders[old_border] {
            let index = super::resources::intern_payload(
                styles,
                kind::BEGIN_BORDERS,
                kind::END_BORDERS,
                kind::BORDER,
                &border,
                limits,
            )?;
            xf[XF_BORDER..XF_BORDER + 2].copy_from_slice(&index.to_le_bytes());
            applied |= APPLY_BORDER;
        }
    }
    if let Some(code) = &format.number_format
        && !current_code(
            styles,
            u16::from_le_bytes([xf[XF_NUMBER_FORMAT], xf[XF_NUMBER_FORMAT + 1]]),
            code,
            limits,
        )?
    {
        let id = match builtin_number_format(code) {
            Some(id) => id,
            None => super::resources::intern_number_format(styles, code, limits)?,
        };
        if usize::from(id) != read_index(&xf, XF_NUMBER_FORMAT)? {
            xf[XF_NUMBER_FORMAT..XF_NUMBER_FORMAT + 2].copy_from_slice(&id.to_le_bytes());
            applied |= APPLY_NUMBER_FORMAT;
        }
    }
    if format.changes_alignment() {
        let before = xf[XF_ROTATION..=XF_PROPERTIES].to_vec();
        patch_alignment(&mut xf, format)?;
        if xf[XF_ROTATION..=XF_PROPERTIES] != before[..] {
            applied |= APPLY_ALIGNMENT;
        }
    }
    if let Some(locked) = format.locked
        && (xf[XF_PROPERTIES] & 0x10 != 0) != locked
    {
        xf[XF_PROPERTIES] ^= 0x10;
        applied |= APPLY_PROTECTION;
    }
    xf[XF_APPLIED] |= applied;
    if xf == xfs[old_index] {
        return Ok(old);
    }
    let index = super::resources::intern_payload(
        styles,
        kind::BEGIN_CELL_XFS,
        kind::END_CELL_XFS,
        kind::XF,
        &xf,
        limits,
    )?;
    Ok(u32::from(index))
}

#[test]
fn clearing_an_automatic_pattern_color_preserves_excels_encoding() -> Result<()> {
    let mut fill = vec![0; 68];
    fill[0] = 15; // lightGrid
    // Excel sets fValidRGB even on an automatic pattern color.
    fill[4] = 1;
    fill[12..20].copy_from_slice(&color_bytes(Some(0xFF00_FF00)));
    let original = fill.clone();
    let reset = Format {
        fill: Some(None),
        ..Format::default()
    };
    patch_fill(&mut fill, &reset)?;
    assert_eq!(fill, original);
    Ok(())
}

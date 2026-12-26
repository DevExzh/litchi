#![allow(
    clippy::cast_possible_truncation,
    clippy::cast_sign_loss,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation to this codec boundary"
)]

//! Styles writer for XLSB format
//!
//! This module provides functionality to write style information (fonts, fills, borders, etc.)
//! to XLSB binary format files.

use crate::package::error::{Error, Result};
use crate::package::styles::{Border, BorderSide};
use crate::package::styles_table::{Fill, Font};
use crate::raw::Encoder;
use crate::raw::kind;
use crate::styles::{CellFormat, FontDetails, VerticalAlignment};
use std::io::Write;

const DEFAULT_FONT_DETAILS: FontDetails = FontDetails {
    effects: 0,
    script: 0,
    family: 2,
    charset: 0,
    scheme: 2,
};

/// Details of a font given by its name alone. Only the default typeface
/// follows the theme: with a scheme, Excel shows the theme font instead of
/// the named one.
fn details_of(font: &Font) -> FontDetails {
    if font.name == "Calibri" {
        DEFAULT_FONT_DETAILS
    } else {
        FontDetails {
            family: 0,
            scheme: 0,
            ..DEFAULT_FONT_DETAILS
        }
    }
}

/// Differential formatting style for conditional formatting rules.
///
/// Each DXF is serialized as a `BrtDXF` record in styles.bin, referenced
/// by `dxf_id` in `BrtBeginCFRule`.
#[derive(Debug, Clone)]
pub struct DxfStyle {
    /// Fill foreground color (ARGB, e.g. `0xFFFF0000` for red).
    /// When set, the DXF applies a solid fill with this color.
    pub fill_fg_color: Option<u32>,
}

/// Styles writer for XLSB with support for custom fonts, fills, borders, and DXFs
pub struct StylesWriter {
    /// Custom fonts (index 0 is the default font)
    fonts: Vec<(Font, FontDetails)>,
    /// Custom fills (indices 0-1 are default fills)
    fills: Vec<Fill>,
    /// Custom borders (index 0 is the default border)
    borders: Vec<Border>,
    cell_xfs: Vec<CellFormat>,
    pub(crate) default_vertical: VerticalAlignment,
    /// Differential formatting styles referenced by conditional formatting rules
    dxfs: Vec<Vec<u8>>,
}

impl StylesWriter {
    pub(crate) fn font_count(&self) -> usize {
        self.fonts.len()
    }

    /// Create a new styles writer with default styles
    pub fn new() -> Self {
        StylesWriter {
            fonts: vec![(Font::default(), DEFAULT_FONT_DETAILS)],
            fills: vec![
                Fill::default(),
                Fill {
                    pattern_type: 17,
                    ..Fill::default()
                },
            ],
            borders: vec![Border::default()],
            cell_xfs: Vec::new(),
            default_vertical: VerticalAlignment::Top,
            dxfs: Vec::new(),
        }
    }

    /// Add a custom font and return its index
    ///
    /// # Examples
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::StylesWriter;
    /// use litchi_xlsb::package::styles_table::Font;
    ///
    /// let mut styles = StylesWriter::new();
    /// let font = Font {
    ///     name: "Arial".to_string(),
    ///     size: 12.0,
    ///     color: Some(0xFF0000),
    ///     bold: true,
    ///     italic: false,
    ///     underline: false,
    ///     strike: false,
    ///};
    /// let font_id = styles.add_font(font);
    /// ```
    pub fn add_font(&mut self, font: Font) -> usize {
        let details = details_of(&font);
        self.fonts.push((font, details));
        self.fonts.len() - 1
    }

    /// Add a custom fill and return its index
    pub fn add_fill(&mut self, fill: Fill) -> usize {
        self.fills.push(fill);
        self.fills.len() - 1
    }

    /// Add a custom border and return its index
    pub fn add_border(&mut self, border: Border) -> usize {
        self.borders.push(border);
        self.borders.len() - 1
    }

    /// Add a cell XF for use by a worksheet column or cell default.
    ///
    /// The returned index includes the writer's built-in default XF at zero.
    pub fn add_cell_xf(&mut self, format: CellFormat) -> usize {
        self.cell_xfs.push(format);
        self.cell_xfs.len()
    }

    pub(crate) fn cell_xf_count(&self) -> u32 {
        u32::try_from(self.cell_xfs.len() + 1).unwrap_or(u32::MAX)
    }

    /// Add a font or reuse an equal existing font.
    pub fn intern_font(&mut self, font: Font) -> usize {
        let details = details_of(&font);
        self.intern_font_with_details(font, details)
    }

    /// Reuse or add a font with its own family, character set, theme
    /// scheme and vertical alignment. The effects field supplies outline
    /// and shadow. Italic and strikeout come from the font itself.
    pub fn intern_font_with_details(&mut self, font: Font, mut details: FontDetails) -> usize {
        details.effects &= 0x30;
        let value = (font, details);
        if let Some(index) = self.fonts.iter().position(|held| *held == value) {
            return index;
        }
        self.fonts.push(value);
        self.fonts.len() - 1
    }

    /// Add a fill or reuse an equal existing fill.
    pub fn intern_fill(&mut self, fill: Fill) -> usize {
        if let Some(index) = self.fills.iter().position(|held| *held == fill) {
            return index;
        }
        self.add_fill(fill)
    }

    /// Add a border or reuse an equal existing border.
    pub fn intern_border(&mut self, border: Border) -> usize {
        if let Some(index) = self.borders.iter().position(|held| *held == border) {
            return index;
        }
        self.add_border(border)
    }

    /// Add a differential formatting style (DXF) with a solid fill color and
    /// return its 0-based index.
    ///
    /// The returned index is used as `dxf_id` in
    /// [`Rule`](crate::conditional_formatting::Rule).
    ///
    /// # Arguments
    ///
    /// * `fill_color` — ARGB fill color (e.g. `0xFFFF0000` for opaque red)
    ///
    /// # Examples
    ///
    /// ```rust,ignore
    /// let dxf_idx = workbook.styles_mut().add_dxf_fill(0xFFFF0000);
    /// rule.dxf_id = Some(dxf_idx as u32);
    /// ```
    pub fn add_dxf_fill(&mut self, fill_color: u32) -> usize {
        self.dxfs.push(Self::serialize_dxf(&DxfStyle {
            fill_fg_color: Some(fill_color),
        }));
        self.dxfs.len() - 1
    }

    /// Register a differential format and return its zero-based rule ID.
    ///
    /// # Errors
    ///
    /// Returns an error if the format cannot be encoded or the differential
    /// format table has reached its limit.
    pub fn add_differential(
        &mut self,
        style: &crate::conditional_formatting::edit::DifferentialStyle,
    ) -> Result<u32> {
        if self.dxfs.len() >= crate::conditional_formatting::edit::MAX_DIFFERENTIALS {
            return Err(Error::Encoding("too many differential formats"));
        }
        let id = self.dxfs.len() as u32;
        self.dxfs.push(style.encode(crate::raw::Limits::DEFAULT)?);
        Ok(id)
    }

    /// Write styles to binary format
    ///
    /// The layout is intentionally aligned with the minimal `styles.bin`
    /// produced by SheetJS and Excel:
    ///
    /// ```text
    /// BrtBeginStyleSheet
    ///   BrtBeginFonts / BrtFont* / BrtEndFonts         (at least one Calibri font)
    ///   BrtBeginFills / BrtFill* / BrtEndFills         (two fills: none, gray125)
    ///   BrtBeginBorders / BrtBorder* / BrtEndBorders   (one default border)
    ///   BrtBeginCellStyleXFs / BrtXF / BrtEndCellStyleXFs
    ///   BrtBeginCellXFs / BrtXF / BrtEndCellXFs
    ///   BrtBeginStyles / BrtStyle / BrtEndStyles       ("Normal" style)
    ///   BrtBeginDXFs / BrtEndDXFs                      (empty)
    ///   BrtBeginTableStyles / BrtEndTableStyles        (no table styles, only defaults)
    /// BrtEndStyleSheet
    /// ```
    pub(crate) fn write<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        // BrtBeginStyleSheet
        writer.write_record(kind::BEGIN_STYLE_SHEET, &[])?;

        // Fonts, fills, borders
        self.write_default_fonts(writer)?;
        self.write_fills(writer)?;
        self.write_borders(writer)?;

        // Cell style XFs and cell XFs
        self.write_default_cell_style_xfs(writer)?;
        self.write_default_cell_xfs(writer)?;

        // Named styles ("Normal"), DXFs and table styles
        self.write_default_styles(writer)?;
        self.write_default_dxfs(writer)?;
        self.write_default_table_styles(writer)?;

        // BrtEndStyleSheet
        writer.write_record(kind::END_STYLE_SHEET, &[])?;

        Ok(())
    }

    /// Materialize the implicit defaults before allocating an index. A
    /// newly authored resource must never become the default of other cells.
    pub(crate) fn supply_defaults(bytes: &mut Vec<u8>, limits: crate::raw::Limits) -> Result<()> {
        let mut records = crate::raw::Records::new(bytes, limits);
        let mut after = [0; 5];
        let mut at = 0;
        while let Some(record) = records.next() {
            let index = match record?.kind() {
                kind::BEGIN_STYLE_SHEET | kind::END_FMTS => {
                    at = records.offset();
                    continue;
                },
                kind::END_FONTS => 0,
                kind::END_FILLS => 1,
                kind::END_BORDERS => 2,
                kind::END_CELL_STYLE_XFS => 3,
                kind::END_CELL_XFS => 4,
                _ => continue,
            };
            after[index] = records.offset();
            if index == 4 {
                break;
            }
        }
        if !after.contains(&0) || at == 0 {
            return Ok(());
        }
        let defaults = Self::new();
        for index in (0..5).rev().filter(|&i| after[i] == 0) {
            let mut block = Vec::new();
            let mut writer = Encoder::new(&mut block, limits);
            match index {
                0 => defaults.write_default_fonts(&mut writer)?,
                1 => defaults.write_fills(&mut writer)?,
                2 => defaults.write_borders(&mut writer)?,
                3 => defaults.write_default_cell_style_xfs(&mut writer)?,
                _ => defaults.write_default_cell_xfs(&mut writer)?,
            }
            let offset = after[..index].iter().copied().max().unwrap_or(0).max(at);
            bytes.splice(offset..offset, block);
        }
        Ok(())
    }

    /// Write fonts (default and custom)
    fn write_default_fonts<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let Ok(count) = u32::try_from(self.fonts.len()) else {
            return Err(Error::Encoding("too many XLSB fonts"));
        };
        writer.write_record(kind::BEGIN_FONTS, &count.to_le_bytes())?;
        for (font, details) in &self.fonts {
            writer.write_record(kind::FONT, &Self::encode_font(font, *details)?)?;
        }

        writer.write_record(kind::END_FONTS, &[])?;
        Ok(())
    }

    /// Write the standard and user-added pattern fills.
    fn write_fills<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut count_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut count_data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(self.fills.len() as u32)?;
        writer.write_record(kind::BEGIN_FILLS, &count_data)?;

        for fill in &self.fills {
            let fill_data = Self::encode_fill_payload(fill)?;
            writer.write_record(kind::FILL, &fill_data)?;
        }

        writer.write_record(kind::END_FILLS, &[])?;
        Ok(())
    }

    /// Write cell borders as `BrtBorder` records.
    fn write_borders<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut count_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut count_data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(self.borders.len() as u32)?;
        writer.write_record(kind::BEGIN_BORDERS, &count_data)?;

        for border in &self.borders {
            let border_data = Self::encode_border_payload(border)?;
            writer.write_record(kind::BORDER, &border_data)?;
        }

        writer.write_record(kind::END_BORDERS, &[])?;
        Ok(())
    }

    fn write_blxf<W: Write>(writer: &mut Encoder<W>, side: Option<&BorderSide>) -> Result<()> {
        if let Some(side) = side {
            writer.write_u8(side.style as u8)?;
            writer.write_u8(0)?;
            Self::write_brt_color(writer, side.color)?;
        } else {
            writer.write_u16(0)?;
            Self::write_brt_color(writer, None)?;
        }
        Ok(())
    }

    /// Write default cell style XFs (BrtBeginCellStyleXFs / BrtXF / BrtEndCellStyleXFs).
    fn write_default_cell_style_xfs<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut count_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut count_data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(1)?; // one style XF
        writer.write_record(kind::BEGIN_CELL_STYLE_XFS, &count_data)?;

        // Parent index 0xFFFF to indicate no parent XF, matching SheetJS.
        self.write_xf_record(writer, 0xFFFF)?;

        writer.write_record(kind::END_CELL_STYLE_XFS, &[])?;
        Ok(())
    }

    /// Write default cell XFs (cell formats)
    fn write_default_cell_xfs<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut count_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut count_data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(1 + self.cell_xfs.len() as u32)?;
        writer.write_record(kind::BEGIN_CELL_XFS, &count_data)?;

        // Parent index 0 for the normal cell XF.
        self.write_xf_record(writer, 0)?;
        for xf in &self.cell_xfs {
            Self::write_cell_xf_record(writer, xf)?;
        }

        writer.write_record(kind::END_CELL_XFS, &[])?;
        Ok(())
    }

    /// Write default styles table (BrtBeginStyles / BrtStyle / BrtEndStyles).
    fn write_default_styles<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut count_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut count_data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(1)?; // one style: Normal
        writer.write_record(kind::BEGIN_STYLES, &count_data)?;

        let mut style_data = Vec::new();
        let mut sw = Encoder::new(&mut style_data, crate::raw::Limits::DEFAULT);

        // xfId (u32)
        sw.write_u32(0)?;
        // iUsageCount (u16) - minimal value observed in SheetJS
        sw.write_u16(1)?;
        // builtinId (u8) and iLevel (u8)
        sw.write_u8(0)?; // builtinId: Normal
        sw.write_u8(0)?; // iLevel
        // Name as XLWideString; for non-empty strings this matches
        // XLNullableWideString payload.
        sw.write_wide_string("Normal")?;

        writer.write_record(kind::STYLE, &style_data)?;
        writer.write_record(kind::END_STYLES, &[])?;
        Ok(())
    }

    /// Write DXF table (`BrtBeginDXFs` / `BrtDXF`* / `BrtEndDXFs`).
    ///
    /// Each [`DxfStyle`] is serialized as a `BrtDXF` record per [MS-XLSB] 2.4.356.
    fn write_default_dxfs<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        // BrtBeginDXFs: count(u32)
        let mut data = Vec::new();
        let mut temp_writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(self.dxfs.len() as u32)?;
        writer.write_record(kind::BEGIN_DXFS, &data)?;

        for payload in &self.dxfs {
            writer.write_record(kind::DXF, payload)?;
        }

        writer.write_record(kind::END_DXFS, &[])?;
        Ok(())
    }

    /// Serialize a single [`DxfStyle`] into a `BrtDXF` payload.
    ///
    /// Layout per [MS-XLSB] 2.4.356:
    ///   `flags(u16)` + `XFProps(reserved(u16) + cprops(u16) + xfPropArray)`
    fn serialize_dxf(dxf: &DxfStyle) -> Vec<u8> {
        let mut buf = Vec::with_capacity(32);

        // BrtDXF flags: unused(15 bits) + fNewBorder(1 bit) = 0
        buf.extend_from_slice(&0u16.to_le_bytes());

        // XFProps structure
        let mut props: Vec<Vec<u8>> = Vec::new();

        if let Some(color) = dxf.fill_fg_color {
            // XFProp 0x0000: FillPattern = FLSSOLID (1)
            props.push(Self::make_xf_prop(0x0000, &[0x01]));
            // XFProp 0x0002: background XFPropColor (RGBA)
            // CF DXFs use bgColor as the cell fill color per Excel/LO convention:
            // LO finalizeImport() swaps bgColor → patternColor when pattern is solid.
            props.push(Self::make_xf_prop(
                0x0002,
                &Self::make_xf_prop_color_rgba(color),
            ));
        }

        // XFProps: reserved(u16=0) + cprops(u16) + xfPropArray
        buf.extend_from_slice(&0u16.to_le_bytes()); // reserved
        buf.extend_from_slice(&(props.len() as u16).to_le_bytes()); // cprops
        for prop in &props {
            buf.extend_from_slice(prop);
        }

        buf
    }

    /// Build a single XFProp: `xfPropType(u16) + cb(u16) + xfPropDataBlob`.
    ///
    /// `cb` is the total size of this XFProp structure (4-byte header + data).
    fn make_xf_prop(prop_type: u16, data: &[u8]) -> Vec<u8> {
        let cb = (4 + data.len()) as u16;
        let mut buf = Vec::with_capacity(cb as usize);
        buf.extend_from_slice(&prop_type.to_le_bytes());
        buf.extend_from_slice(&cb.to_le_bytes());
        buf.extend_from_slice(data);
        buf
    }

    /// Build an `XFPropColor` blob (8 bytes) for a direct RGBA color.
    ///
    /// Layout per [MS-XLSB] 2.5.161:
    ///   `fValidRGBA(1 bit) + xclrType(7 bits)` + `icv(u8)` + `nTintShade(i16)` + `dwRgba(u32)`
    fn make_xf_prop_color_rgba(argb: u32) -> [u8; 8] {
        let mut buf = [0u8; 8];
        // byte 0: fValidRGBA=0 | xclrType=0x02 (RGBA) → (0x02 << 1) | 0 = 0x04
        buf[0] = 0x04;
        // byte 1: icv = 0 (ignored for RGBA type)
        buf[1] = 0;
        // bytes 2-3: nTintShade = 0 (no tint)
        buf[2] = 0;
        buf[3] = 0;
        // bytes 4-7: dwRgba in RGBA byte order.
        // ARGB input: 0xAARRGGBB → dwRgba expects RGBA: 0xRRGGBBAA
        let a = ((argb >> 24) & 0xFF) as u8;
        let r = ((argb >> 16) & 0xFF) as u8;
        let g = ((argb >> 8) & 0xFF) as u8;
        let b = (argb & 0xFF) as u8;
        buf[4] = r;
        buf[5] = g;
        buf[6] = b;
        buf[7] = a;
        buf
    }

    /// Write minimal table styles (BrtBeginTableStyles / BrtEndTableStyles) with
    /// zero styles but default names matching SheetJS and Excel.
    fn write_default_table_styles<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        let mut data = Vec::new();
        let mut temp_writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
        temp_writer.write_u32(0)?; // cnt = 0
        temp_writer.write_wide_string("TableStyleMedium9")?;
        temp_writer.write_wide_string("PivotStyleMedium4")?;
        writer.write_record(kind::BEGIN_TABLE_STYLES, &data)?;
        writer.write_record(kind::END_TABLE_STYLES, &[])?;
        Ok(())
    }

    /// Write a minimal BrtXF for the Normal style and its default cell format.
    ///
    /// Layout (16 bytes):
    ///
    /// ```text
    /// u16 ixfeParent
    /// u16 numFmtId
    /// u16 iFont
    /// u16 iFill
    /// u16 ixBorder
    /// u8  trot
    /// u8  indent
    /// u8  flags
    /// u8  flags
    /// u8  xfGrbitAtr
    /// u8  reserved
    /// ```
    fn write_xf_record<W: Write>(&self, writer: &mut Encoder<W>, ixfe_parent: u16) -> Result<()> {
        let mut xf_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut xf_data, crate::raw::Limits::DEFAULT);

        temp_writer.write_u16(ixfe_parent)?;
        temp_writer.write_u16(0)?; // numFmtId
        temp_writer.write_u16(0)?; // iFont
        temp_writer.write_u16(0)?; // iFill
        temp_writer.write_u16(0)?; // ixBorder
        temp_writer.write_u8(0)?; // trot
        temp_writer.write_u8(0)?; // indent
        temp_writer.write_u8((self.default_vertical as u8) << 3)?;
        temp_writer.write_u8(0)?; // flags
        temp_writer.write_u8(0)?; // xfGrbitAtr
        temp_writer.write_u8(0)?; // reserved

        writer.write_record(kind::XF, &xf_data)?;
        Ok(())
    }

    fn write_cell_xf_record<W: Write>(writer: &mut Encoder<W>, xf: &CellFormat) -> Result<()> {
        let mut data = Vec::with_capacity(16);
        let mut temp = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
        temp.write_u16(0)?;
        temp.write_u16(xf.num_fmt_id as u16)?;
        temp.write_u16(xf.font_id as u16)?;
        temp.write_u16(xf.fill_id as u16)?;
        temp.write_u16(xf.border_id as u16)?;
        let alignment = xf.alignment.as_ref().cloned().unwrap_or_default();
        temp.write_u8(alignment.rotation)?;
        temp.write_u8(alignment.indent)?;
        let horizontal = alignment.horizontal as u8;
        let vertical = (alignment.vertical as u8) << 3;
        temp.write_u8(horizontal | vertical | if alignment.wrap_text { 0x40 } else { 0 })?;
        temp.write_u8(
            (alignment.text_direction & 0x03) << 2 | if alignment.shrink_to_fit { 0x01 } else { 0 },
        )?;
        temp.write_u8(0)?;
        temp.write_u8(0)?;
        Ok(writer.write_record(kind::XF, &data)?)
    }

    /// Helper to write a BrtFont payload for the simplified Font structure
    /// used by this crate. This closely follows SheetJS'
    /// `write_BrtFont` implementation.
    pub(crate) fn encode_font_payload(font: &Font) -> Result<Vec<u8>> {
        Self::encode_font(font, details_of(font))
    }

    fn encode_font(font: &Font, details: FontDetails) -> Result<Vec<u8>> {
        if details.family > 5 || details.script > 2 || details.scheme > 2 {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "invalid XLSB font family, vertical alignment or theme scheme",
            ));
        }
        let height = (font.size * 20.0).round();
        if !font.size.is_finite() || !(20.0..=8191.0).contains(&height) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "the font size is outside the XLSB range",
            ));
        }
        let name_len = font.name.encode_utf16().count();
        if !(1..=31).contains(&name_len) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "the font name length is outside the XLSB range",
            ));
        }

        let mut font_data = Vec::new();
        let mut temp_writer = Encoder::new(&mut font_data, crate::raw::Limits::DEFAULT);

        // Height in twips (size * 20)
        temp_writer.write_u16(height as u16)?;

        let mut grbit = details.effects;
        if font.italic {
            grbit |= 0x02;
        }
        if font.strike {
            grbit |= 0x08;
        }
        temp_writer.write_u16(grbit)?;

        // Weight: 0x02BC for bold, 0x0190 for normal.
        let weight = if font.bold { 0x02BC } else { 0x0190 };
        temp_writer.write_u16(weight)?;

        temp_writer.write_u16(details.script)?;

        // Underline style: 1 = single underline, 0 = none.
        temp_writer.write_u8(if font.underline { 1 } else { 0 })?;

        temp_writer.write_u8(details.family)?;
        temp_writer.write_u8(details.charset)?;
        temp_writer.write_u8(0)?; // reserved

        Self::write_brt_color(&mut temp_writer, font.color)?;

        temp_writer.write_u8(details.scheme)?;

        // Font name as XLWideString.
        temp_writer.write_wide_string(&font.name)?;

        Ok(font_data)
    }

    pub(crate) fn encode_fill_payload(fill: &Fill) -> Result<Vec<u8>> {
        if !matches!(fill.pattern_type, 0..=18) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "build_xlsb",
                "the fill pattern is outside the XLSB pattern vocabulary",
            ));
        }
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
        writer.write_u32(fill.pattern_type)?;
        Self::write_brt_color(&mut writer, fill.fg_color)?;
        Self::write_brt_color(&mut writer, fill.bg_color)?;
        for _ in 0..12 {
            writer.write_u32(0)?;
        }
        Ok(data)
    }

    pub(crate) fn encode_border_payload(border: &Border) -> Result<Vec<u8>> {
        if border.vertical.is_some() || border.horizontal.is_some() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "build_xlsb",
                "vertical and horizontal table borders are not XLSB border fields",
            ));
        }
        if (border.diagonal_down || border.diagonal_up) && border.diagonal.is_none() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "diagonal border direction requires a diagonal border",
            ));
        }
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);
        writer.write_u8(u8::from(border.diagonal_down) | (u8::from(border.diagonal_up) << 1))?;
        Self::write_blxf(&mut writer, border.top.as_ref())?;
        Self::write_blxf(&mut writer, border.bottom.as_ref())?;
        Self::write_blxf(&mut writer, border.left.as_ref())?;
        Self::write_blxf(&mut writer, border.right.as_ref())?;
        Self::write_blxf(&mut writer, border.diagonal.as_ref())?;
        Ok(data)
    }

    /// Write an automatic or direct ARGB `BrtColor`.
    fn write_brt_color<W: Write>(writer: &mut Encoder<W>, color: Option<u32>) -> Result<()> {
        if let Some(argb) = color {
            // fValidRGB=1, xColorType=2 (direct ARGB).
            writer.write_u8((2 << 1) | 1)?;
            writer.write_u8(0)?; // index is ignored for direct colors
            writer.write_u16(0)?; // no tint or shade
            writer.write_u8(((argb >> 16) & 0xFF) as u8)?;
            writer.write_u8(((argb >> 8) & 0xFF) as u8)?;
            writer.write_u8((argb & 0xFF) as u8)?;
            writer.write_u8(((argb >> 24) & 0xFF) as u8)?;
        } else {
            writer.write_u32(0)?;
            writer.write_u32(0)?;
        }
        Ok(())
    }
}

impl Default for StylesWriter {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::styles::BorderStyle;
    use crate::package::styles_table::StylesTable;

    #[test]
    fn test_styles_writer_new() {
        let writer = StylesWriter::new();
        assert_eq!(writer.fonts.len(), 1); // Default font
        assert_eq!(writer.fills.len(), 2); // Two default fills
        assert_eq!(writer.borders.len(), 1); // Default border
        assert!(writer.dxfs.is_empty());
    }

    #[test]
    fn test_styles_writer_default() {
        let writer: StylesWriter = Default::default();
        assert_eq!(writer.fonts.len(), 1);
        assert_eq!(writer.fills.len(), 2);
    }

    #[test]
    fn test_add_font() {
        let mut writer = StylesWriter::new();
        let font = Font {
            name: "Arial".to_string(),
            size: 12.0,
            color: None,
            bold: true,
            italic: false,
            underline: false,
            strike: false,
        };
        let idx = writer.add_font(font);
        assert_eq!(idx, 1); // Index after default font
        // A named typeface does not follow the theme font.
        assert_eq!((writer.fonts[0].1.scheme, writer.fonts[1].1.scheme), (2, 0));
        assert_eq!(writer.fonts.len(), 2);
    }

    #[test]
    fn test_add_fill() {
        let mut writer = StylesWriter::new();
        let fill = Fill::default();
        let idx = writer.add_fill(fill);
        assert_eq!(idx, 2); // Index after default fills
        assert_eq!(writer.fills.len(), 3);
    }

    #[test]
    fn writes_and_reads_direct_font_and_pattern_fill_colors() {
        let mut styles = StylesWriter::new();
        styles.add_font(Font {
            name: "Arial".to_string(),
            size: 12.0,
            color: Some(0x80402010),
            bold: true,
            italic: true,
            underline: true,
            strike: true,
        });
        styles.add_fill(Fill {
            pattern_type: 1,
            fg_color: Some(0xFFFF0000),
            bg_color: Some(0x4000FF00),
        });
        styles.add_border(Border {
            top: Some(BorderSide {
                style: BorderStyle::Thin,
                color: Some(0xFF112233),
            }),
            diagonal: Some(BorderSide {
                style: BorderStyle::Double,
                color: Some(0x80402010),
            }),
            diagonal_down: true,
            ..Border::default()
        });

        let mut bytes = Vec::new();
        styles
            .write(&mut Encoder::new(&mut bytes, crate::raw::Limits::DEFAULT))
            .unwrap();
        let parsed = StylesTable::from_bytes(&bytes, crate::raw::Limits::DEFAULT).unwrap();

        let font = parsed.get_font(1).unwrap();
        assert_eq!(font.name, "Arial");
        assert_eq!(font.size, 12.0);
        assert_eq!(font.color, Some(0x80402010));
        assert!(font.bold);
        assert!(font.italic);
        assert!(font.underline);
        assert!(font.strike);

        assert_eq!(parsed.get_fill(1).unwrap().pattern_type, 17);
        let fill = parsed.get_fill(2).unwrap();
        assert_eq!(fill.pattern_type, 1);
        assert_eq!(fill.fg_color, Some(0xFFFF0000));
        assert_eq!(fill.bg_color, Some(0x4000FF00));

        let border = parsed.get_border(1).unwrap();
        assert_eq!(border.top.as_ref().unwrap().style, BorderStyle::Thin);
        assert_eq!(border.top.as_ref().unwrap().color, Some(0xFF112233));
        assert_eq!(border.diagonal.as_ref().unwrap().style, BorderStyle::Double);
        assert_eq!(border.diagonal.as_ref().unwrap().color, Some(0x80402010));
        assert!(border.diagonal_down);
        assert!(!border.diagonal_up);
    }

    #[test]
    fn direct_brt_color_uses_rgba_byte_order() {
        let mut bytes = Vec::new();
        StylesWriter::write_brt_color(
            &mut Encoder::new(&mut bytes, crate::raw::Limits::DEFAULT),
            Some(0x80402010),
        )
        .unwrap();
        assert_eq!(bytes, [5, 0, 0, 0, 0x40, 0x20, 0x10, 0x80]);
    }

    #[test]
    fn test_add_border() {
        let mut writer = StylesWriter::new();
        let border = Border::default();
        let idx = writer.add_border(border);
        assert_eq!(idx, 1); // Index after default border
        assert_eq!(writer.borders.len(), 2);
    }

    #[test]
    fn test_add_dxf_fill() {
        let mut writer = StylesWriter::new();
        let idx1 = writer.add_dxf_fill(0xFFFF0000); // Red
        let idx2 = writer.add_dxf_fill(0xFF00FF00); // Green

        assert_eq!(idx1, 0);
        assert_eq!(idx2, 1);
        assert_eq!(writer.dxfs.len(), 2);
        for (payload, rgb) in writer.dxfs.iter().zip([0xFF0000, 0x00FF00]) {
            let style = crate::conditional_formatting::edit::DifferentialStyle::parse(
                payload,
                crate::raw::Limits::DEFAULT,
            )
            .unwrap();
            assert_eq!(style.fill, Some(rgb));
        }
    }

    #[test]
    fn test_serialize_dxf_empty() {
        let dxf = DxfStyle {
            fill_fg_color: None,
        };
        let payload = StylesWriter::serialize_dxf(&dxf);
        assert!(!payload.is_empty());
        // Should have flags (2 bytes) + XFProps header (4 bytes)
        assert_eq!(payload.len(), 6);
    }

    #[test]
    fn test_serialize_dxf_with_color() {
        let dxf = DxfStyle {
            fill_fg_color: Some(0xFFFF0000), // Red
        };
        let payload = StylesWriter::serialize_dxf(&dxf);
        assert!(!payload.is_empty());
        // Should include fill pattern prop and color prop
    }

    #[test]
    fn test_make_xf_prop() {
        let prop = StylesWriter::make_xf_prop(0x0000, &[0x01]);
        assert_eq!(prop.len(), 5); // 2 bytes type + 2 bytes cb + 1 byte data
    }

    #[test]
    fn test_make_xf_prop_color_rgba() {
        let color = StylesWriter::make_xf_prop_color_rgba(0xFFFF0000); // ARGB red
        assert_eq!(color.len(), 8);
        // Check RGBA byte order (RRGGBBAA)
        assert_eq!(color[4], 0xFF); // R
        assert_eq!(color[5], 0x00); // G
        assert_eq!(color[6], 0x00); // B
        assert_eq!(color[7], 0xFF); // A
    }

    #[test]
    fn test_dxf_style_clone() {
        let dxf = DxfStyle {
            fill_fg_color: Some(0xFF00FF00),
        };
        let cloned = dxf.clone();
        assert_eq!(cloned.fill_fg_color, dxf.fill_fg_color);
    }

    #[test]
    fn test_dxf_style_debug() {
        let dxf = DxfStyle {
            fill_fg_color: Some(0xFF0000FF),
        };
        let debug_str = format!("{:?}", dxf);
        assert!(debug_str.contains("DxfStyle"));
    }
}

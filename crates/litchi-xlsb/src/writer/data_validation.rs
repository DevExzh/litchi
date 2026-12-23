#![allow(
    clippy::cast_possible_truncation,
    clippy::cast_possible_wrap,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation to this codec boundary"
)]

//! Data validation binary serialization for XLSB writer.
//!
//! Serializes classic `BrtDVal` records and Office 2013 `BrtDVal14` future
//! records, including lossless pre-encoded formulas and validation UI state.
//!
//! # BrtDVal binary layout
//!
//! ```text
//! flags          u32   — packed bit-field (type, error style, operator, booleans)
//! ranges         BinRangeList
//! errorTitle     XLWideString  (i32 char count + UTF-16LE)
//! errorMessage   XLWideString
//! inputTitle     XLWideString
//! inputMessage   XLWideString
//! formula1       BIFF12 formula (i32 cb_ptg + PTG bytes + i32 cb_adddata + adddata)
//! formula2       BIFF12 formula (i32 cb_ptg + PTG bytes + i32 cb_adddata + adddata)
//! ```
//!
//! ## Flag packing (per LibreOffice)
//!
//! | Bits  | Field           |
//! |-------|-----------------|
//! | 0-3   | Validation type |
//! | 4-6   | Error style     |
//! | 7     | String list     |
//! | 8     | Allow blank     |
//! | 9     | No dropdown     |
//! | 18    | Show input msg  |
//! | 19    | Show error msg  |
//! | 20-23 | Operator        |

use crate::package::data_validation::{
    RecordKind, Settings, Validation, validate_dval_list_formula,
};
use crate::package::error::{Error, Result};
use crate::package::formula::ParsedFormula;
use crate::raw::Encoder;
use crate::raw::kind;
use crate::writer::bin_range::{CellRange, parse_range_list, write_bin_range_list};
use std::io::Write;

/// Write classic and Office 2013 validation collections as required.
pub fn write_data_validations<W: Write>(
    writer: &mut Encoder<W>,
    validations: &[Validation],
    classic_settings: Settings,
    extension14_settings: Settings,
    limits: crate::raw::Limits,
) -> Result<()> {
    limits.validate()?;
    if validations.is_empty() {
        return Ok(());
    }
    for rule in validations {
        validate_rule(rule)?;
    }

    let classic = validations
        .iter()
        .filter(|rule| rule.record_kind == RecordKind::Classic)
        .collect::<Vec<_>>();
    let extension14 = validations
        .iter()
        .filter(|rule| rule.record_kind == RecordKind::Extension14)
        .collect::<Vec<_>>();
    if classic.len() > 65_534 || extension14.len() > 65_534 {
        return Err(invalid("a validation collection exceeds 65,534 rules"));
    }
    write_classic_collection(writer, &classic, classic_settings, limits)?;
    write_extension14_collection(writer, &extension14, extension14_settings, limits)
}

fn begin_classic<W: Write>(
    writer: &mut Encoder<W>,
    count: usize,
    settings: Settings,
) -> Result<()> {
    // BrtBeginDVals payload: DVals structure (18 bytes) per [MS-XLSB] 2.5.36.
    //
    // Layout:
    //   fWnClosed(1 bit) + reserved(15 bits)  — u16 (2 bytes)
    //   xLeft                                 — u32 (4 bytes)
    //   yTop                                  — u32 (4 bytes)
    //   unused3                               — u32 (4 bytes, MUST be 0)
    //   idvMac                                — u32 (4 bytes, count of BrtDVal)
    let mut dvals_buf = Vec::with_capacity(18);
    dvals_buf.extend_from_slice(&u16::from(settings.input_prompts_disabled).to_le_bytes());
    dvals_buf.extend_from_slice(&u32::from(settings.prompt_x).to_le_bytes());
    dvals_buf.extend_from_slice(&u32::from(settings.prompt_y).to_le_bytes());
    dvals_buf.extend_from_slice(&0u32.to_le_bytes()); // unused3
    dvals_buf.extend_from_slice(&(count as u32).to_le_bytes()); // idvMac
    writer.write_record(kind::BEGIN_D_VALS, &dvals_buf)?;

    Ok(())
}

/// Preflight for conversion: classic rules already have their formula
/// operands. The returned payload can be published repeatedly without
/// reinterpreting the A1 range or re-encoding the strings.
pub(crate) fn prepare_classic(rule: &Validation) -> Result<Vec<u8>> {
    if rule.record_kind != RecordKind::Classic
        || rule.list_formula.is_some()
        || (rule.formula1.is_some() && rule.formula1_binary.is_none() && !rule.string_list)
        || (rule.formula2.is_some() && rule.formula2_binary.is_none())
    {
        return Err(invalid("a compiled classic rule is required"));
    }
    let ranges = validate_rule(rule)?;
    serialize_classic(rule, crate::raw::Limits::DEFAULT, &ranges)
}

pub(crate) fn write_prepared<W: Write>(
    writer: &mut Encoder<W>,
    payloads: &[Vec<u8>],
    settings: Settings,
) -> Result<()> {
    begin_classic(writer, payloads.len(), settings)?;
    for payload in payloads {
        writer.write_record(kind::D_VAL, payload)?;
    }
    writer.write_record(kind::END_D_VALS, &[])?;
    Ok(())
}

fn write_classic_collection<W: Write>(
    writer: &mut Encoder<W>,
    validations: &[&Validation],
    settings: Settings,
    limits: crate::raw::Limits,
) -> Result<()> {
    if validations.is_empty() {
        return Ok(());
    }

    begin_classic(writer, validations.len(), settings)?;
    for &dv in validations {
        if let Some(list_formula) = &dv.list_formula {
            write_list_override(writer, list_formula, limits)?;
        }
        let payload = serialize_data_validation(dv, limits)?;
        writer.write_record(kind::D_VAL, &payload)?;
    }

    writer.write_record(kind::END_D_VALS, &[])?;
    Ok(())
}

fn write_extension14_collection<W: Write>(
    writer: &mut Encoder<W>,
    validations: &[&Validation],
    settings: Settings,
    limits: crate::raw::Limits,
) -> Result<()> {
    if validations.is_empty() {
        return Ok(());
    }
    let mut begin = Vec::with_capacity(22);
    begin.extend_from_slice(&0u32.to_le_bytes());
    begin.extend_from_slice(&u16::from(settings.input_prompts_disabled).to_le_bytes());
    begin.extend_from_slice(&u32::from(settings.prompt_x).to_le_bytes());
    begin.extend_from_slice(&u32::from(settings.prompt_y).to_le_bytes());
    begin.extend_from_slice(&0u32.to_le_bytes());
    begin.extend_from_slice(&(validations.len() as u32).to_le_bytes());
    writer.write_record(kind::BEGIN_D_VALS14, &begin)?;
    for &validation in validations {
        writer.write_record(
            kind::D_VAL14,
            &serialize_extension14_validation(validation, limits)?,
        )?;
    }
    writer.write_record(kind::END_D_VALS14, &[])?;
    Ok(())
}

/// The records of one classic validation: its optional `BrtDValList`
/// override and its `BrtDVal` (the edit family splices these into an
/// existing collection).
pub(crate) fn encode_classic_records(
    dv: &Validation,
    limits: crate::raw::Limits,
) -> Result<Vec<u8>> {
    validate_rule(dv)?;
    let mut out = Vec::new();
    let mut writer = Encoder::new(&mut out, limits);
    if let Some(list_formula) = &dv.list_formula {
        write_list_override(&mut writer, list_formula, limits)?;
    }
    writer.write_record(kind::D_VAL, &serialize_data_validation(dv, limits)?)?;
    Ok(out)
}

fn write_list_override<W: Write>(
    writer: &mut Encoder<W>,
    formula: &str,
    limits: crate::raw::Limits,
) -> Result<()> {
    let mut payload = Vec::new();
    write_xl_wide_string(&mut payload, formula, limits)?;
    // MS-XLSB ACDVALLIST and ACProductVersion: one Excel (product 0)
    // version 0x0E02 entry, with fileExtension set for later versions.
    writer.write_record(kind::AC_BEGIN, &[1, 0, 2, 14, 0, 128])?;
    writer.write_record(kind::D_VAL_LIST, &payload)?;
    writer.write_record(kind::AC_END, &[])?;
    Ok(())
}

/// Serialize a single [`Validation`] into the `BrtDVal` binary payload.
impl Validation {
    /// Compile a literal list without interpreting numeric-looking entries
    /// as numbers. The result can be reused for independent validation rules.
    pub fn inline_choices(value: &str) -> Result<ParsedFormula> {
        let units = value.encode_utf16().count();
        if units > 255 {
            return Err(Error::InvalidFormula(
                "inline validation list exceeds 255 UTF-16 units",
            ));
        }
        let mut rgce = Vec::with_capacity(3 + 2 * units);
        rgce.push(0x17);
        rgce.extend_from_slice(&(units as u16).to_le_bytes());
        for unit in value.encode_utf16() {
            rgce.extend_from_slice(&unit.to_le_bytes());
        }
        Ok(ParsedFormula {
            rgce,
            rgcb: Vec::new(),
        })
    }

    /// Check the complete binary encoding before staging a validation.
    pub fn validate_for_write(&self, limits: crate::raw::Limits) -> Result<()> {
        let mut writer = Encoder::new(std::io::sink(), limits);
        write_data_validations(
            &mut writer,
            std::slice::from_ref(self),
            Settings::default(),
            Settings::default(),
            limits,
        )
    }
}

#[cfg(test)]
thread_local! {
    pub(crate) static SERIALIZED_RULES:std::cell::Cell<usize>=const{std::cell::Cell::new(0)};
}

fn serialize_data_validation(dv: &Validation, limits: crate::raw::Limits) -> Result<Vec<u8>> {
    let ranges = parse_range_list(&dv.cell_ranges)?;
    serialize_classic(dv, limits, &ranges)
}

fn serialize_classic(
    dv: &Validation,
    limits: crate::raw::Limits,
    ranges: &[CellRange],
) -> Result<Vec<u8>> {
    #[cfg(test)]
    SERIALIZED_RULES.set(SERIALIZED_RULES.get() + 1);
    let extra = dv.formula1_binary.as_ref().map_or(0, |f| f.rgce.len());
    let mut buf = Vec::with_capacity(160 + extra);
    buf.extend_from_slice(&common_flags(dv).to_le_bytes());
    write_bin_range_list(ranges, &mut buf)?;
    // --- XLWideStrings: errorTitle, errorMessage, inputTitle, inputMessage ---
    write_xl_nullable_wide_string(&mut buf, dv.error_title.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.error_text.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.input_title.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.input_text.as_deref(), limits)?;

    // --- formula1 (BIFF12 formula: cb_ptg + PTG bytes + cb_adddata + adddata) ---
    let formula1_text =
        if dv.formula1.is_none() && dv.formula1_binary.is_none() && dv.list_formula.is_some() {
            Some("\"\"")
        } else {
            dv.formula1.as_deref().or(dv.list_formula.as_deref())
        };
    write_biff12_formula(
        &mut buf,
        ranges[0],
        dv.formula1_binary.as_ref(),
        formula1_text,
        dv.string_list,
    )?;

    // --- formula2 ---
    write_biff12_formula(
        &mut buf,
        ranges[0],
        dv.formula2_binary.as_ref(),
        dv.formula2.as_deref(),
        false,
    )?;

    finish_payload(buf, limits)
}

/// Write an `XLWideString` (u32 character count + UTF-16LE code units).
fn write_xl_wide_string(buf: &mut Vec<u8>, s: &str, limits: crate::raw::Limits) -> Result<()> {
    limits.validate()?;
    let utf16: Vec<u16> = s.encode_utf16().collect();
    if utf16.len() > limits.string_units() {
        return Err(Error::from(crate::raw::Error::StringLimit {
            units: utf16.len(),
            limit: limits.string_units(),
            offset: 0,
        }));
    }
    buf.extend_from_slice(&(utf16.len() as u32).to_le_bytes());
    for ch in &utf16 {
        buf.extend_from_slice(&ch.to_le_bytes());
    }
    Ok(())
}

fn write_xl_nullable_wide_string(
    buf: &mut Vec<u8>,
    value: Option<&str>,
    limits: crate::raw::Limits,
) -> Result<()> {
    match value {
        Some(value) => write_xl_wide_string(buf, value, limits),
        None => {
            buf.extend_from_slice(&u32::MAX.to_le_bytes());
            Ok(())
        },
    }
}

fn finish_payload(buf: Vec<u8>, limits: crate::raw::Limits) -> Result<Vec<u8>> {
    limits.validate()?;
    if buf.len() > limits.payload() {
        return Err(Error::from(crate::raw::Error::PayloadLimit {
            length: buf.len(),
            limit: limits.payload(),
            offset: 0,
        }));
    }
    Ok(buf)
}

/// Write a BIFF12 formula.
///
/// Layout (per `OoxFormulaParserImpl::importBiff12Formula` in LO):
///
/// ```text
/// cb_ptg     i32   — byte count of PTG token stream
/// ptg_bytes  [u8]  — PTG tokens (cb_ptg bytes)
/// cb_adddata i32   — byte count of additional data (0 for simple formulas)
/// adddata    [u8]  — additional data (cb_adddata bytes)
/// ```
///
/// Formula text is compiled with the XLSB formula compiler. Inline string-list
/// values use a single `PtgStr`, matching Excel and LibreOffice behavior.
///
/// When no formula is provided, we write `cb_ptg = 0` + `cb_adddata = 0`
/// (8 bytes total) since both formulas are always consumed unconditionally
/// by the reader.
fn write_biff12_formula(
    buf: &mut Vec<u8>,
    base: CellRange,
    binary: Option<&ParsedFormula>,
    formula: Option<&str>,
    string_list: bool,
) -> Result<()> {
    if let Some(binary) = compile_formula(base, binary, formula, string_list)? {
        buf.extend_from_slice(&(binary.rgce.len() as u32).to_le_bytes());
        buf.extend_from_slice(&binary.rgce);
        buf.extend_from_slice(&(binary.rgcb.len() as u32).to_le_bytes());
        buf.extend_from_slice(&binary.rgcb);
        return Ok(());
    }
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    Ok(())
}

fn serialize_extension14_validation(
    dv: &Validation,
    limits: crate::raw::Limits,
) -> Result<Vec<u8>> {
    let ranges = parse_range_list(&dv.cell_ranges)?;
    let formula1 = compile_formula(
        ranges[0],
        dv.formula1_binary.as_ref(),
        dv.formula1.as_deref(),
        dv.string_list,
    )?;
    let formula2 = compile_formula(
        ranges[0],
        dv.formula2_binary.as_ref(),
        dv.formula2.as_deref(),
        false,
    )?;
    let formula_count = usize::from(formula1.is_some()) + usize::from(formula2.is_some());
    let mut buf = Vec::with_capacity(160);
    let header_flags: u32 = 0x02 | if formula_count == 0 { 0 } else { 0x04 };
    buf.extend_from_slice(&header_flags.to_le_bytes());
    buf.extend_from_slice(&1u32.to_le_bytes());
    buf.extend_from_slice(&2u32.to_le_bytes());
    write_bin_range_list(&ranges, &mut buf)?;
    if formula_count != 0 {
        buf.extend_from_slice(&(formula_count as u32).to_le_bytes());
        for formula in [formula1.as_ref(), formula2.as_ref()].into_iter().flatten() {
            buf.extend_from_slice(&2u32.to_le_bytes());
            buf.extend_from_slice(&(formula.rgce.len() as u32).to_le_bytes());
            buf.extend_from_slice(&(formula.rgcb.len() as u32).to_le_bytes());
            buf.extend_from_slice(&formula.rgce);
            buf.extend_from_slice(&formula.rgcb);
        }
    }

    let mut flags = common_flags(dv);
    if formula1.is_some() {
        flags |= 0x0100_0000;
    }
    if formula2.is_some() {
        flags |= 0x0200_0000;
    }
    buf.extend_from_slice(&flags.to_le_bytes());
    write_xl_nullable_wide_string(&mut buf, dv.error_title.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.error_text.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.input_title.as_deref(), limits)?;
    write_xl_nullable_wide_string(&mut buf, dv.input_text.as_deref(), limits)?;
    finish_payload(buf, limits)
}

fn compile_formula<'a>(
    base: CellRange,
    binary: Option<&'a ParsedFormula>,
    formula: Option<&str>,
    string_list: bool,
) -> Result<Option<std::borrow::Cow<'a, ParsedFormula>>> {
    if let Some(binary) = binary {
        return Ok(Some(std::borrow::Cow::Borrowed(binary)));
    }
    let Some(text) = formula.filter(|text| !text.is_empty()) else {
        return Ok(None);
    };
    let compiled = if string_list {
        compile_string_list(text)?
    } else {
        crate::package::formula::text::Compiler::compile_validation(
            text,
            base.row_first,
            base.col_first,
            None,
        )?
    };
    Ok(Some(std::borrow::Cow::Owned(compiled)))
}

fn common_flags(dv: &Validation) -> u32 {
    let mut flags = u32::from(dv.validation_type) | (u32::from(dv.error_style) << 4);
    if dv.string_list {
        flags |= 0x80;
    }
    if dv.allow_blank {
        flags |= 0x100;
    }
    if !dv.show_dropdown {
        flags |= 0x200;
    }
    flags |= u32::from(dv.ime_mode) << 10;
    if dv.show_input_message {
        flags |= 0x0004_0000;
    }
    if dv.show_error_message {
        flags |= 0x0008_0000;
    }
    flags | (u32::from(dv.operator) << 20)
}

fn inline_value(text: &str) -> Result<&str> {
    let value = text
        .strip_prefix('"')
        .and_then(|text| text.strip_suffix('"'))
        .unwrap_or(text);
    let length = value.encode_utf16().count();
    if length > 255 {
        return Err(Error::InvalidFormula(
            "inline validation string list has UTF-16 units; maximum is 255 (use list_formula for BrtDValList)",
        ));
    }
    Ok(value)
}

fn compile_string_list(text: &str) -> Result<ParsedFormula> {
    inline_value(text)?;
    let mut rgce = Vec::new();
    build_ptg_for_value(text, &mut rgce);
    Ok(ParsedFormula {
        rgce,
        rgcb: Vec::new(),
    })
}

fn validate_rule(dv: &Validation) -> Result<Vec<CellRange>> {
    if dv.validation_type > 7 {
        return Err(invalid("validation type exceeds 7"));
    }
    if dv.error_style > 2 {
        return Err(invalid("error style exceeds 2"));
    }
    if dv.ime_mode > 10 {
        return Err(invalid("IME mode exceeds 10"));
    }
    if !matches!(dv.validation_type, 0 | 3 | 7) && dv.operator > 7 {
        return Err(invalid("operator exceeds 7"));
    }
    if dv.record_kind == RecordKind::Extension14 && dv.list_formula.is_some() {
        return Err(invalid(
            "BrtDValList overrides are only valid for classic BrtDVal rules",
        ));
    }
    if let Some(list_formula) = &dv.list_formula {
        validate_dval_list_formula(list_formula)?;
    }
    if dv.string_list
        && dv.formula1_binary.is_none()
        && dv.list_formula.is_none()
        && let Some(formula) = dv.formula1.as_deref()
    {
        inline_value(formula)?;
    }
    for (_name, value, maximum) in [
        ("error title", dv.error_title.as_deref(), 32),
        ("error message", dv.error_text.as_deref(), 225),
        ("prompt title", dv.input_title.as_deref(), 32),
        ("prompt message", dv.input_text.as_deref(), 255),
    ] {
        if value.is_some_and(|text| text.encode_utf16().count() > maximum) {
            return Err(invalid("exceeds UTF-16 code units"));
        }
    }
    for (_name, formula) in [
        ("formula1", dv.formula1_binary.as_ref()),
        ("formula2", dv.formula2_binary.as_ref()),
    ] {
        if let Some(formula) = formula {
            if formula.rgce.is_empty() || formula.rgce.len() > 16_384 {
                return Err(Error::InvalidFormula("token length is outside 116,384"));
            }
            if formula.rgcb.len() > u32::MAX as usize {
                return Err(Error::InvalidFormula("ancillary stream is too large"));
            }
        }
    }
    let first = dv.formula1_binary.is_some()
        || dv
            .formula1
            .as_deref()
            .is_some_and(|value| !value.is_empty())
        || dv
            .list_formula
            .as_deref()
            .is_some_and(|value| !value.is_empty());
    let second = dv.formula2_binary.is_some()
        || dv
            .formula2
            .as_deref()
            .is_some_and(|value| !value.is_empty());
    let required = match dv.validation_type {
        0 => (false, false),
        3 | 7 => (true, false),
        _ if dv.operator <= 1 => (true, true),
        _ => (true, false),
    };
    if (first, second) != required {
        return Err(Error::InvalidFormula(
            "validation formula presence / does not match required /",
        ));
    }
    let ranges = parse_range_list(&dv.cell_ranges)?;
    let maximum = if dv.record_kind == RecordKind::Classic {
        8_191
    } else {
        usize::MAX
    };
    if ranges.is_empty() || ranges.len() > maximum {
        return Err(invalid(
            "validation range count is outside its allowed range",
        ));
    }
    if ranges.iter().any(|range| {
        range.row_first > range.row_last
            || range.col_first > range.col_last
            || range.row_last >= 1_048_576
            || range.col_last >= 16_384
    }) {
        return Err(invalid("invalid validation target range"));
    }
    Ok(ranges)
}

fn invalid(_value: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::InvalidValue,
        "build_xlsb",
        "the data-validation value is outside the XLSB vocabulary",
    )
}

/// Build the most appropriate PTG token for a formula value string.
///
/// # Token formats (per LO `formulaparser.cxx`)
///
/// - `PtgInt`  (0x1E): `opcode(1) + value(u16)` = 3 bytes
/// - `PtgNum`  (0x1F): `opcode(1) + value(f64)` = 9 bytes
/// - `PtgStr`  (0x17): `opcode(1) + cch(i16) + UTF-16LE` (per
///   `BiffHelper::readString(rStrm, false)` — no flags byte)
fn build_ptg_for_value(text: &str, ptg: &mut Vec<u8>) {
    // Try integer first (PtgInt: 0x1E + u16)
    if let Ok(n) = text.parse::<u64>()
        && let Ok(n) = u16::try_from(n)
    {
        ptg.push(0x1E);
        ptg.extend_from_slice(&n.to_le_bytes());
        return;
    }

    // Try float (PtgNum: 0x1F + f64)
    if let Ok(f) = text.parse::<f64>() {
        ptg.push(0x1F);
        ptg.extend_from_slice(&f.to_le_bytes());
        return;
    }

    // Strip outer quotes for string literals (e.g. `"Hello"` → `Hello`)
    let s = text
        .strip_prefix('"')
        .and_then(|t| t.strip_suffix('"'))
        .unwrap_or(text);

    // PtgStr: 0x17 + cch(i16) + UTF-16LE
    let utf16: Vec<u16> = s.encode_utf16().collect();
    ptg.push(0x17);
    ptg.extend_from_slice(&(utf16.len() as i16).to_le_bytes());
    for ch in &utf16 {
        ptg.extend_from_slice(&ch.to_le_bytes());
    }
}

#[cfg(test)]
mod tests;

#![allow(
    clippy::cast_possible_wrap,
    clippy::cast_sign_loss,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation to this codec boundary"
)]

//! Bounded `BrtName` parsing and defined-name formula construction.

use super::model::{Definition, validate_name};
use super::{Error, Result};
use crate::formula::{ParsedFormula, ptg_types};
use crate::leniency::{ReservedFieldDefect, Tolerance};
use crate::raw::{Cursor, Limits, kind};

/// The reserved high bits of the `BrtName` flag word.
const NAME_RESERVED_FLAGS: u32 = 0xFFFC_0000;

/// Maximum bytes accepted for one `BrtName` payload.
pub const MAX_RECORD_BYTES: usize = 64 * 1024 * 1024;
/// Maximum UTF-16 units accepted by the raw nullable-string reader.
const MAX_WIDE_STRING_UNITS: usize = 32_767;
/// Maximum UTF-16 units in an `XLNameWideString`.
const MAX_NAME_UNITS: usize = 255;
/// Maximum UTF-16 units in the `BrtName` comment field.
const MAX_COMMENT_UNITS: usize = 255;
/// Maximum UTF-16 units in each macro description field.
const MAX_MACRO_DESCRIPTION_UNITS: usize = 32_767;

/// Parse one complete `BrtName` payload, refusing every defect.
///
/// This standalone function cannot report repairs, so it also rejects the
/// reserved flag bits and trailing bytes an opened workbook repairs and
/// records; see [`crate::leniency`].
pub fn parse(data: &[u8], limits: Limits) -> Result<Definition> {
    parse_with(data, 0, Tolerance::refusing(), limits)
}

/// Parse one `BrtName` payload, masking reserved flag bits and ignoring
/// trailing payload bytes through `tolerance`. `ordinal` locates the record
/// among the workbook's `BrtName` records.
pub(crate) fn parse_with(
    data: &[u8],
    ordinal: u32,
    tolerance: Tolerance<'_>,
    limits: Limits,
) -> Result<Definition> {
    details(data, ordinal, tolerance, limits).map(|(definition, _, _)| definition)
}

pub(crate) fn details(
    data: &[u8],
    ordinal: u32,
    tolerance: Tolerance<'_>,
    limits: Limits,
) -> Result<(Definition, Option<String>, u32)> {
    let (definition, comment, flags, _) = complete(data, ordinal, tolerance, limits)?;
    Ok((definition, comment, flags))
}

/// Transfer also needs ancillary bytes (for example array constants).
pub(crate) fn body(data: &[u8], limits: Limits) -> Result<ParsedFormula> {
    let (name, _, _, rgcb) = complete(data, 0, Tolerance::refusing(), limits)?;
    Ok(ParsedFormula {
        rgce: name.formula.unwrap_or_default(),
        rgcb,
    })
}

/// The payload with another comment; every other field keeps its bytes.
pub(crate) fn with_comment(data: &[u8], comment: Option<&str>, limits: Limits) -> Result<Vec<u8>> {
    let units = comment.map_or(0, |text| text.encode_utf16().count());
    let units = match u32::try_from(units) {
        Ok(count) if units <= MAX_COMMENT_UNITS => count,
        _ => {
            return Err(Error::InvalidFormula(
                "BrtName comment exceeds 255 characters",
            ));
        },
    };
    let mut cursor = Cursor::new(data, "BrtName", limits);
    // Flags, shortcut key and scope come before the name.
    cursor.skip(9)?;
    cursor.read_wide_string()?;
    let (_, formula) = ParsedFormula::parse(&data[cursor.position()..], limits)?;
    cursor.skip(formula)?;
    let start = cursor.position();
    if cursor.read_nullable_wide_string()?.as_deref() == comment {
        return Ok(data.to_vec());
    }
    let mut out = data[..start].to_vec();
    match comment {
        Some(text) => {
            out.extend_from_slice(&units.to_le_bytes());
            out.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
        },
        None => out.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
    out.extend_from_slice(&data[cursor.position()..]);
    Ok(out)
}

fn complete(
    data: &[u8],
    ordinal: u32,
    mut tolerance: Tolerance<'_>,
    limits: Limits,
) -> Result<(Definition, Option<String>, u32, Vec<u8>)> {
    limits.validate()?;
    if data.len() > MAX_RECORD_BYTES {
        return Err(Error::InvalidLength {
            expected: MAX_RECORD_BYTES,
            found: data.len(),
        });
    }
    if data.len() > limits.payload() {
        return Err(Error::Wire(crate::raw::Error::PayloadLimit {
            length: data.len(),
            limit: limits.payload(),
            offset: 0,
        }));
    }
    if data.len() < 13 {
        return Err(Error::InvalidLength {
            expected: 13,
            found: data.len(),
        });
    }

    let parse_limits = Limits::new(
        MAX_RECORD_BYTES.min(limits.payload()),
        MAX_WIDE_STRING_UNITS.min(limits.string_units()),
    );
    let mut cursor = Cursor::new(data, "BrtName", parse_limits);
    let mut flags = cursor.read_u32()?;
    // MS-XLSB 2.4.647: the 14 reserved bits MUST be 0 and MUST be ignored.
    if flags & NAME_RESERVED_FLAGS != 0 {
        tolerance.tolerate(
            ReservedFieldDefect::NameFlags,
            kind::NAME,
            ordinal,
            flags & NAME_RESERVED_FLAGS,
            || Error::InvalidFormula("BrtName reserved flags are nonzero"),
        )?;
        flags &= !NAME_RESERVED_FLAGS;
    }
    let hidden = (flags & 0x0001) != 0;
    let f_func = (flags & 0x0002) != 0;
    let f_ob = (flags & 0x0004) != 0;
    let f_proc = (flags & 0x0008) != 0;
    let function = f_proc;
    if (f_func || f_ob) && !f_proc {
        return Err(Error::InvalidFormula("BrtName macro type requires fProc"));
    }
    let function_group = (flags >> 6) & 0x01FF;
    if !f_proc && function_group != 0 {
        return Err(Error::InvalidFormula(
            "BrtName non-macro has a function group",
        ));
    }
    let ch_key = cursor.read_u8()?;
    if (f_func || !f_proc) && ch_key != 0 {
        return Err(Error::InvalidFormula(
            "BrtName has invalid macro shortcut key",
        ));
    }
    if f_proc && !f_func && ch_key < 0x20 {
        if ch_key != 0 {
            return Err(Error::InvalidFormula(
                "BrtName has invalid macro shortcut key",
            ));
        }
        tolerance.tolerate(
            crate::leniency::LayoutDefect::NameWithoutShortcut,
            kind::NAME,
            ordinal,
            0,
            || Error::InvalidFormula("BrtName has invalid macro shortcut key"),
        )?;
    }

    let sheet_id_raw = cursor.read_u32()? as i32;
    let sheet_id = if sheet_id_raw == -1 {
        None
    } else {
        Some(sheet_id_raw as u32)
    };

    let name = tolerance.read_wide_string(&mut cursor, kind::NAME, ordinal)?;
    if name.encode_utf16().count() > MAX_NAME_UNITS {
        return Err(Error::InvalidFormula("defined name length is outside 1255"));
    }
    validate_name(&name)?;

    let formula_start = cursor.position();
    let (parsed_formula, formula_bytes) =
        ParsedFormula::parse(&data[formula_start..], parse_limits).map_err(Error::from)?;
    cursor.skip(formula_bytes)?;

    let comment = tolerance.read_nullable_wide_string(&mut cursor, kind::NAME, ordinal)?;
    if comment
        .as_ref()
        .is_some_and(|value| value.encode_utf16().count() > MAX_COMMENT_UNITS)
    {
        return Err(Error::InvalidFormula(
            "BrtName comment exceeds 255 characters",
        ));
    }

    // Excel omits the entire description block for a VBA procedure without
    // a description. If present, all four strings must still be complete.
    if f_proc && (!f_ob || cursor.remaining() != 0) {
        for index in 0..4 {
            let value = tolerance.read_nullable_wide_string(&mut cursor, kind::NAME, ordinal)?;
            if matches!(index, 0 | 3) && value.is_some() {
                return Err(Error::InvalidFormula(
                    "BrtName macro unused string is not NULL",
                ));
            }
            if matches!(index, 1 | 2)
                && value
                    .as_ref()
                    .is_some_and(|text| text.encode_utf16().count() > MAX_MACRO_DESCRIPTION_UNITS)
            {
                return Err(Error::InvalidFormula(
                    "BrtName macro description exceeds 32,767 characters",
                ));
            }
        }
    }
    let trailing = cursor.remaining();
    tolerance.tolerate_trailing(kind::NAME, ordinal, trailing, || {
        Error::InvalidFormula("BrtName has trailing bytes")
    })?;

    Ok((
        Definition {
            name,
            formula: Some(parsed_formula.rgce),
            sheet_id,
            hidden,
            function,
        },
        comment,
        flags,
        parsed_formula.rgcb,
    ))
}

impl Definition {
    pub(crate) fn binding(&self, ordinal: usize, flags: u32) -> litchi_sheet::names::NameBinding {
        let builtin = (flags & 0x20 != 0)
            .then(|| litchi_sheet::names::BuiltinName::from_name(&self.name))
            .flatten();
        let mut binding = litchi_sheet::names::NameBinding::new(
            ordinal,
            litchi_sheet::names::NameScope::from_sheet(self.sheet_id.map(|i| i as usize)),
            builtin,
            self.name.clone(),
        );
        binding.hidden = self.hidden;
        binding.kind = litchi_sheet::names::NameKind {
            function: flags & 2 != 0,
            vb_procedure: flags & 4 != 0,
            xlm: flags & 8 != 0 && flags & 4 == 0,
        };
        binding
    }

    /// Parse one complete `BrtName` payload.
    pub fn parse(data: &[u8], limits: Limits) -> Result<Self> {
        parse(data, limits)
    }

    /// Create a 3D area formula token stream for a workbook-local range.
    ///
    /// `sheet_id` is the zero-based workbook sheet index. The workbook's
    /// self extern-sheet table reserves the first two entries for the
    /// workbook and `#REF!`, so sheet references start at index two.
    pub fn area3d_formula(
        sheet_id: u32,
        first_row: u32,
        last_row: u32,
        first_col: u16,
        last_col: u16,
    ) -> Result<Vec<u8>> {
        area3d_formula(sheet_id, first_row, last_row, first_col, last_col)
    }
}

/// Create a 3D area formula token stream for a workbook-local sheet range.
pub fn area3d_formula(
    sheet_id: u32,
    first_row: u32,
    last_row: u32,
    first_col: u16,
    last_col: u16,
) -> Result<Vec<u8>> {
    if first_row > last_row || last_row >= 1_048_576 || first_col > last_col || last_col >= 16_384 {
        return Err(Error::Formula(crate::formula::Error::InvalidCellReference(
            "named range (, )..=(, )",
        )));
    }
    let sheet_index = u16::try_from(sheet_id)
        .ok()
        .and_then(|value| value.checked_add(2))
        .ok_or(Error::InvalidFormula(
            "sheet index cannot be represented in the extern-sheet table",
        ))?;
    let mut formula = Vec::with_capacity(15);
    formula.push(ptg_types::PTG_AREA_3D);
    formula.extend_from_slice(&sheet_index.to_le_bytes());
    formula.extend_from_slice(&first_row.to_le_bytes());
    formula.extend_from_slice(&last_row.to_le_bytes());
    formula.extend_from_slice(&first_col.to_le_bytes());
    formula.extend_from_slice(&last_col.to_le_bytes());
    Ok(formula)
}

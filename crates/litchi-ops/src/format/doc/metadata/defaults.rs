//! Word document defaults use the Normal style and the STSHI font slots.
use super::super::{
    edit,
    marks_write::{boolean, invalid, section::refused},
    spec::DOCUMENT_PROPS,
};
use crate::{
    Code, PropValue, Props, Result,
    value::{Length, LengthContext, Scalar, parse_number},
};
use litchi_doc::{
    body_text::{CharacterValue as C, ParagraphValue as P, ScriptFont, StyleEdits},
    parts::pap::ParagraphFlag,
};

pub(in crate::format::doc) fn stage(group: &mut StyleEdits<'_>, props: &Props<'_>) -> Result<bool> {
    let mut fonts = [None; 4];
    let mut paragraph = Vec::new();
    let mut character = Vec::new();
    let mut line = None;
    let mut seen = 0u32;
    let mut first = "";
    for (k, v) in props.iter() {
        let name = k.as_str();
        if first.is_empty() {
            first = name;
        }
        let Some(i) = DOCUMENT_PROPS[25..38]
            .iter()
            .chain(&DOCUMENT_PROPS[59..63])
            .position(|s| s.name.eq_ignore_ascii_case(name))
        else {
            return Err(refused(name, "unknown DOC document default"));
        };
        if seen & (1 << i) != 0 {
            return Err(refused(name, "a DOC default cannot be assigned twice"));
        }
        seen |= 1 << i;
        if v.is_null() {
            return Err(refused(name, "use an explicit DOC document default"));
        }
        match i {
            0..=3 => {
                let font = v
                    .as_text()
                    .filter(|s| !s.trim().is_empty())
                    .ok_or_else(|| invalid("expected a font name", name))?;
                fonts[i] = Some((font, name));
            },
            4 | 10 | 11 => {
                let kind = DOCUMENT_PROPS[25 + i].ty;
                let emu = v
                    .with_coerced(kind, |scalar| match scalar {
                        Some(Scalar::Length(length)) => Ok(length.emu()),
                        _ => Err(invalid("expected a Word length", name)),
                    })
                    .map_err(|e| e.with_property_wire(name))?;
                // DOCX rounds after coercion to EMUs, before checking the destination field.
                let unit = if i == 4 { 6350 } else { 635 };
                let units = emu.checked_add(unit / 2).map(|n| n / unit);
                match (i, units) {
                    (4, Some(n @ 2..=3276)) => character.push(C::Size(n as u16)),
                    (4, _) => return Err(refused(name, "DOC size must be 1 through 1638 points")),
                    (10, Some(n @ 0..=31680)) => paragraph.push(P::SpaceBefore(n as u16)),
                    (11, Some(n @ 0..=31680)) => paragraph.push(P::SpaceAfter(n as u16)),
                    _ => {
                        return Err(refused(
                            name,
                            "DOC paragraph spacing cannot exceed 22 inches",
                        ));
                    },
                }
            },
            5 => character.push(C::Color(edit::color(v).map_err(|e| {
                if e.code() == Code::UnsupportedCapability {
                    refused(name, "DOC colors are opaque RGB values or auto")
                } else {
                    e.with_property_wire(name)
                }
            })?)),
            6 => character.push(C::Bold(boolean(v, name)?)),
            7 => character.push(C::Italic(boolean(v, name)?)),
            8 => paragraph.push(P::Flag(ParagraphFlag::RightToLeft, boolean(v, name)?)),
            9 => {
                let mut v = v.reborrow();
                if let Some(s) = v.as_text() {
                    if ["start", "end", "numTab"]
                        .iter()
                        .any(|a| s.eq_ignore_ascii_case(a))
                    {
                        return Err(refused(
                            name,
                            "this paragraph alignment has no DOC equivalent",
                        ));
                    }
                    if s.eq_ignore_ascii_case("both") {
                        v = PropValue::from("justify");
                    }
                }
                paragraph.push(
                    edit::paragraph_value("align", &v)
                        .map_err(|e| e.with_property_wire(name))?
                        .ok_or_else(|| refused(name, "unsupported DOC paragraph default"))?,
                );
            },
            12 => line = Some(spacing(v, name)?),
            _ => paragraph.push(P::Flag(
                [
                    ParagraphFlag::AutoSpaceDE,
                    ParagraphFlag::AutoSpaceDN,
                    ParagraphFlag::Kinsoku,
                    ParagraphFlag::OverflowPunct,
                ][i - 13],
                boolean(v, name)?,
            )),
        }
    }
    // Reassigning the reported face must preserve distinct script
    // defaults. An actual face change supplies all unspecified slots.
    let shorthand = fonts[0].filter(|(name, _)| !group.has_default_font(name));
    fonts[0] = shorthand;
    for (i, face) in fonts.into_iter().enumerate() {
        // Resolve the shorthand and its overrides before adding any font.
        if let Some((face, key)) = face.or(shorthand) {
            group
                .register_font(face)
                .map_err(|_| refused(key, "the DOC font table cannot store this font"))?;
            character.push(match i {
                0 => C::Font(face),
                1 => C::ScriptFont(ScriptFont::EastAsian, face),
                2 => C::HighAnsiFont(face),
                _ => C::ScriptFont(ScriptFont::Complex, face),
            });
        }
    }
    group
        .stage_defaults(&character, &paragraph, line)
        .map_err(|_| {
            if let Some(key) = group.property()
                && group.sheet().conflicting_defaults().contains(&key)
            {
                return refused(
                    super::super::marks_write::section::spelling(props, key),
                    "DOC paragraph styles without a parent disagree on this property. Set it on the intended style instead.",
                );
            }
            if let Some(key @ ("docDefaults.bold" | "docDefaults.italic")) = group.property() {
                let spelling = super::super::marks_write::section::spelling(props, key);
                return refused(
                    spelling,
                    "DOC cannot preserve relative emphasis across these formatting runs",
                );
            }
            refused(first, "the DOC default style cannot store this formatting")
        })
}

pub(in crate::format::doc) fn spacing(value: &PropValue<'_>, key: &str) -> Result<i16> {
    let s = value
        .as_text()
        .ok_or_else(|| invalid("lineSpacing expects a value such as '1.15x' or '12pt'", key))?
        .trim();
    let height = if ["pt", "cm", "in"].iter().any(|unit| {
        s.get(s.len().saturating_sub(2)..)
            .is_some_and(|u| u.eq_ignore_ascii_case(unit))
    }) {
        let length = Length::parse_in(s, LengthContext::WordSpacing)
            .map_err(|_| invalid("lineSpacing expects a non-negative Word length", key))?;
        -((length.emu() as f64 / 635.0).round())
    } else {
        let number = parse_number(s.strip_suffix(['x', 'X', '%']).unwrap_or(s).trim())
            .map_err(|_| invalid("lineSpacing must contain a finite number", key))?;
        if number <= 0.0 {
            return Err(invalid("lineSpacing must be positive", key));
        }
        let n = if s.ends_with('%') {
            number / 100.0
        } else {
            number
        };
        (n * 240.0).round_ties_even()
    };
    if !height.is_finite() || height.abs() > f64::from(i32::MAX) {
        return Err(invalid(
            "lineSpacing is outside the Word integer range",
            key,
        ));
    }
    if height == 0.0 || height.abs() > 31680.0 {
        return Err(refused(key, "lineSpacing is outside the DOC range"));
    }
    Ok(height as i16)
}

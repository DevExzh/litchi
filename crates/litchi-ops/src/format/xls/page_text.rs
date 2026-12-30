//! Excel header and footer strings. An unmarked prefix belongs to the
//! center section. Escaped ampersands and quoted fonts contain no commands.

use std::ops::Range;

use litchi_core::FileFormat;
use litchi_xls::sheet_features::edit::{Edit, PageChange, PrintSettings};

use super::spec::{ALTERNATE, SECTIONS, SHEET_PROPS};
use crate::error::{Code, Error, Result};

const MARKS: [&str; 3] = ["&L", "&C", "&R"];

fn sections(text: &str) -> Option<[Option<Range<usize>>; 3]> {
    let mut result = [None, None, None];
    let (mut start, mut side) = (0, 1);
    let mut tail = text;
    while let Some(at) = tail.find('&') {
        let end = text.len() - tail.len() + at;
        tail = &tail[at + 1..];
        let code = tail.chars().next()?;
        tail = &tail[code.len_utf8()..];
        if code == '"' {
            tail = tail.split_once('"')?.1;
        } else if let Some(next) = "LCR".find(code.to_ascii_uppercase()) {
            if end != 0 && result[side].replace(start..end).is_some() {
                return None;
            }
            start = end + 2;
            side = next;
        }
    }
    if !text.is_empty() && result[side].replace(start..text.len()).is_some() {
        return None;
    }
    Some(result)
}

fn raw(print: &PrintSettings, slot: usize) -> Option<&str> {
    match slot {
        0 => Some(&print.header),
        1 => Some(&print.footer),
        _ => {
            let hf = print.header_footer.as_ref()?;
            match slot {
                2 if hf.diff_odd_even() => Some(hf.even_header()),
                3 if hf.diff_odd_even() => Some(hf.even_footer()),
                4 if hf.diff_first() => Some(hf.first_header()),
                5 if hf.diff_first() => Some(hf.first_footer()),
                _ => None,
            }
        },
    }
}

pub(super) fn value(print: &PrintSettings, index: usize) -> Option<&str> {
    if index < SECTIONS {
        return raw(print, index - ALTERNATE + 2);
    }
    let offset = index - SECTIONS;
    let text = raw(print, offset / 3)?;
    text.get(sections(text)?[offset % 3].take()?)
        .filter(|s| !s.is_empty())
}

fn error(index: usize, code: Code, reason: &'static str) -> Error {
    Error::new(code, reason)
        .with_format(FileFormat::Xls)
        .with_property_wire(SHEET_PROPS[index].name)
}

pub(super) fn validate(index: usize, text: &str) -> Result<()> {
    if text.contains('\0') || text.encode_utf16().take(256).count() > 255 {
        return Err(error(
            index,
            Code::InvalidValue,
            "use at most 255 UTF-16 units without NUL",
        ));
    }
    if index >= SECTIONS
        && !text.is_empty()
        && !sections(text).is_some_and(|s| s[1] == Some(0..text.len()))
    {
        return Err(error(
            index,
            Code::InvalidValue,
            "omit section switches and use && for a literal ampersand",
        ));
    }
    Ok(())
}

pub(super) fn apply(
    edit: &mut Edit,
    sheet: usize,
    page: &mut PageChange,
    changes: &[(usize, String)],
) -> Result<()> {
    let current = edit.print_settings(sheet).map_err(|_| {
        error(
            changes[0].0,
            Code::UnsupportedProperty,
            "repair the worksheet page settings in Excel before editing sections",
        )
    })?;
    let mut alternate = current.header_footer.clone().unwrap_or_else(|| {
        let mut hf = Box::<litchi_xls::HeaderFooter>::default();
        hf.set_scale_with_doc(true);
        hf.set_align_margins(true);
        hf
    });
    let mut changed = false;
    let field = |index| {
        changes
            .iter()
            .find(|(i, _)| *i == index)
            .map(|(_, s)| s.as_str())
    };
    for slot in 0_usize..6 {
        let whole = match slot {
            0 => page.header.as_deref(),
            1 => page.footer.as_deref(),
            _ => field(ALTERNATE + slot - 2),
        };
        let first = SECTIONS + slot * 3;
        let original = raw(&current, slot);
        let mut text = whole.or(original).unwrap_or_default().to_owned();
        let mut key = ALTERNATE + slot.saturating_sub(2);
        for (side, marker) in MARKS.iter().enumerate() {
            let Some(replacement) = field(first + side) else {
                continue;
            };
            key = first + side;
            if whole.is_some() {
                return Err(error(
                    key,
                    Code::InvalidArgument,
                    "choose the entire header or footer or its sections",
                ));
            }
            let mut spans = sections(&text).ok_or_else(|| {
                error(
                    key,
                    Code::UnsupportedProperty,
                    "replace the entire header or footer to resolve ambiguous section codes",
                )
            })?;
            if let Some(span) = spans[side].take() {
                text.replace_range(span, replacement);
            } else if !replacement.is_empty() {
                text.push_str(marker);
                text.push_str(replacement);
            }
        }
        if original == Some(&text) || whole.is_none() && original.is_none() && text.is_empty() {
            continue;
        }
        if slot < 2 && whole.is_some() {
            continue;
        }
        if litchi_sheet::print::Settings::picture_fields(&text).count()
            > litchi_sheet::print::Settings::picture_fields(original.unwrap_or_default()).count()
        {
            return Err(error(
                key,
                Code::UnsupportedProperty,
                "insert a header or footer picture in Excel before using &G",
            ));
        }
        if text.encode_utf16().count() > 255 {
            return Err(error(
                key,
                Code::UnsupportedProperty,
                "shorten the combined header or footer to 255 UTF-16 units",
            ));
        }
        match slot {
            0 => page.header = Some(text),
            1 => page.footer = Some(text),
            _ => {
                changed = true;
                match slot {
                    2 => alternate.set_even(text, alternate.even_footer().into()),
                    3 => alternate.set_even(alternate.even_header().into(), text),
                    4 => alternate.set_first(text, alternate.first_footer().into()),
                    _ => alternate.set_first(alternate.first_header().into(), text),
                }
                .map_err(|_| error(key, Code::InvalidValue, "invalid header or footer"))?;
            },
        }
    }
    if changed {
        page.header_footer = Some(alternate);
    }
    Ok(())
}

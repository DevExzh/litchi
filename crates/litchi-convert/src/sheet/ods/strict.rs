//! Source checks for strict Excel to ODS conversion. The authoring workbook
//! no longer has the original XML spelling of a numeric cell.

use crate::{Category, FileFormat, Result};
use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_opc::{OpcPackage, constants::content_type};
use quick_xml::{Reader, events::Event};

#[cold]
pub(super) fn check_worksheets(pkg: &OpcPackage, expected: usize) -> Result<()> {
    let refuse = |category| crate::route::unverified(FileFormat::Xlsx, FileFormat::Ods, category);
    // Part iteration order is unspecified. Check every worksheet before
    // evaluating the font table so a workbook with both problems has one
    // stable first finding, regardless of the output verification setting.
    let mut checked = 0;
    for part in pkg
        .iter_parts()
        .filter(|p| p.content_type() == content_type::SML_WORKSHEET)
    {
        if !pkg
            .get_part(part.partname())
            .is_ok_and(|raw| plain_values(raw.blob()))
        {
            return Err(refuse(Category::Cells));
        }
        checked += 1;
    }
    if checked != expected {
        return Err(refuse(Category::Cells));
    }

    let mut styles = pkg
        .iter_parts()
        .filter(|p| p.content_type() == content_type::SML_STYLES);
    let Some(part) = styles.next() else {
        return Err(refuse(Category::Fonts));
    };
    if styles.next().is_some()
        || !pkg
            .get_part(part.partname())
            .is_ok_and(|raw| plain_font(raw.blob()))
    {
        return Err(refuse(Category::Fonts));
    }
    Ok(())
}

/// Excel column units depend on the Normal font, which can differ from
/// the fonts in the cell model. Require a single explicit, unscaled face
/// so the style parent and the cell cannot pick different metrics.
fn plain_font(xml: &[u8]) -> bool {
    let mut reader = Reader::from_reader(xml);
    let mut in_font = false;
    let (mut name, mut size) = (false, false);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag)) if tag.local_name().as_ref() == b"font" => {
                if in_font || name || size {
                    return false;
                }
                in_font = true;
            },
            Ok(Event::Empty(tag)) if tag.local_name().as_ref() == b"font" => return false,
            Ok(Event::End(tag)) if tag.local_name().as_ref() == b"font" => {
                if !name || !size {
                    return false;
                }
                in_font = false;
            },
            Ok(Event::Start(tag) | Event::Empty(tag)) if in_font => {
                let Ok(Some(value)) = unqualified_attribute_value(&tag, b"val", reader.decoder())
                else {
                    return false;
                };
                match tag.local_name().as_ref() {
                    b"name" if !name && value == "Calibri" => name = true,
                    b"sz" if !size && value.parse::<f64>() == Ok(11.0) => size = true,
                    _ => return false,
                }
            },
            Ok(Event::Eof) => return !in_font && name && size,
            Ok(_) => {},
            Err(_) => return false,
        }
    }
}

/// Calc and the native reader can disagree on trimmed or split values.
/// Read the original bytes without trimming, unescaping or joining events.
/// Accept one plain decimal token per value, including prefixed XML tags.
fn plain_values(xml: &[u8]) -> bool {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag)) if tag.local_name().as_ref() == b"v" => {
                let Ok(Event::Text(value)) = reader.read_event() else {
                    return false;
                };
                if !decimal(value.as_ref())
                    || !matches!(reader.read_event(), Ok(Event::End(end)) if end.name() == tag.name())
                {
                    return false;
                }
            },
            Ok(Event::Empty(tag)) if tag.local_name().as_ref() == b"v" => return false,
            Ok(Event::Eof) => return true,
            Ok(_) => {},
            Err(_) => return false,
        }
    }
}

fn decimal(raw: &[u8]) -> bool {
    let unsigned = raw.strip_prefix(b"-").unwrap_or(raw);
    let mut parts = unsigned.split(|&byte| byte == b'.');
    let digits = |s: &[u8]| !s.is_empty() && s.iter().all(u8::is_ascii_digit);
    parts.next().is_some_and(digits) && parts.next().is_none_or(digits) && parts.next().is_none()
}

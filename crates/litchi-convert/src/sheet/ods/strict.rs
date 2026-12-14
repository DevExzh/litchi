//! Source checks for strict Excel to ODS conversion. The authoring workbook
//! no longer has the original XML spelling of a numeric cell.

use crate::{Category, FileFormat, Result};
use litchi_opc::{OpcPackage, constants::content_type};
use quick_xml::{Reader, events::Event};

pub(super) fn check_worksheets(pkg: &OpcPackage, expected: usize) -> Result<()> {
    let refuse = || crate::route::unverified(FileFormat::Xlsx, FileFormat::Ods, Category::Cells);
    let mut checked = 0;
    for part in pkg.iter_parts() {
        if part.content_type() == content_type::SML_WORKSHEET {
            if !plain_values(part.blob()) {
                return Err(refuse());
            }
            checked += 1;
        }
    }
    if checked != expected {
        return Err(refuse());
    }
    Ok(())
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

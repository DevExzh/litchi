//! Inspect references in parts that the grid editor preserves verbatim.

use super::{GridResult, Shift, rules::Offsets};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{Reader, events::Event};

const INVALID: &str = "unreadable drawing, control or sparkline formula";

#[inline(never)]
pub(super) fn alternate(bytes: &[u8]) -> bool {
    memchr::memmem::find(bytes, b"AlternateContent").is_some()
}

impl Shift<'_> {
    pub(super) fn links(self, bytes: &[u8], sheet: &str, local: Option<bool>) -> GridResult<()> {
        self.check_links(bytes, sheet, local, local == Some(true) && alternate(bytes))
    }

    pub(super) fn check_links(
        self,
        bytes: &[u8],
        sheet: &str,
        local: Option<bool>,
        stationary: bool,
    ) -> GridResult<()> {
        let mut reader = Reader::from_reader(bytes);
        let step = [(
            self,
            Offsets {
                strict: true,
                ..Default::default()
            },
        )];
        let check = |s: &str| {
            if s.contains('<') {
                return Err(INVALID);
            }
            let expr = quick_xml::escape::unescape(s).map_err(|_| INVALID)?;
            if expr.is_empty() || Self::formula(&expr, sheet, local, &step)?.is_some() {
                return Err(INVALID);
            }
            Ok(())
        };
        let mut sparkline = None;
        let mut root = false;
        let mut depth = 0usize;
        loop {
            let start = bytes.len() - reader.get_ref().len();
            let event = reader.read_event().map_err(|_| INVALID)?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::End(t) => {
                    depth = depth.checked_sub(1).ok_or(INVALID)?;
                    if t.local_name().as_ref() == b"sparkline"
                        && sparkline.take() != Some((true, true))
                    {
                        return Err(INVALID);
                    }
                    continue;
                },
                Event::Eof => {
                    return (root && depth == 0 && sparkline.is_none())
                        .then_some(())
                        .ok_or(INVALID);
                },
                Event::DocType(_) => return Err(INVALID),
                _ => continue,
            };
            if depth == 0 && std::mem::replace(&mut root, true) {
                return Err(INVALID);
            }
            let key = tag.local_name();
            if stationary && matches!(key.as_ref(), b"from" | b"to") {
                if empty {
                    return Err(INVALID);
                }
                reader.read_to_end(tag.name()).map_err(|_| INVALID)?;
                let (across, (at, _), _) =
                    self.marker(&bytes[start..bytes.len() - reader.get_ref().len()], 0)?;
                if self
                    .bounds()
                    .is_none_or(|(lo, hi)| (lo..=hi).contains(&across))
                    && at >= self.at
                {
                    return Err(
                        "the edit intersects a control or alternate drawing anchor. Move that object first",
                    );
                }
                continue;
            }
            if key.as_ref() == b"sparkline"
                && (empty || sparkline.replace((false, false)).is_some())
            {
                return Err(INVALID);
            }
            if key.as_ref().starts_with(b"Fmla") || matches!(key.as_ref(), b"f" | b"sqref") {
                if empty {
                    return Err(INVALID);
                }
                let raw = reader.read_text(tag.name()).map_err(|_| INVALID)?;
                let value = std::str::from_utf8(&raw).map_err(|_| INVALID)?;
                if let Some((formula, location)) = &mut sparkline {
                    let flag = if key.as_ref() == b"sqref" {
                        litchi_sheet::Cell::from_a1(value.trim()).map_err(|_| INVALID)?;
                        location
                    } else {
                        formula
                    };
                    if std::mem::replace(flag, true) {
                        return Err(INVALID);
                    }
                }
                check(value)?;
            } else {
                depth += usize::from(!empty);
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|_| INVALID)?;
                    if attr.value.is_empty() {
                        continue;
                    }
                    let key = attr.key.local_name();
                    let key = key.as_ref();
                    if key == b"link" && tag.local_name().as_ref() == b"oleObject" {
                        let expr = attr
                            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                            .map_err(|_| INVALID)?;
                        if Self::formula(&expr, sheet, local, &[(self, Offsets::default())])?
                            .is_some()
                        {
                            return Err(INVALID);
                        }
                    } else if key.starts_with(b"fmla")
                        || matches!(
                            key,
                            b"textlink" | b"linkedCell" | b"listFillRange" | b"macro"
                        )
                    {
                        check(std::str::from_utf8(&attr.value).map_err(|_| INVALID)?)?;
                    } else if key == b"href" {
                        let target = attr
                            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                            .map_err(|_| INVALID)?;
                        if target.starts_with('#')
                            && litchi_spreadsheet_drawing::grid::is_moved(&target, sheet, &|area| {
                                self.moves(area)
                            })
                        {
                            return Err(INVALID);
                        }
                    }
                }
            }
        }
    }
}

//! Address a hyperlink by its cell, including the optional adjacent tooltip.

use super::{
    Area, Edit, Error, HLINK, HLINK_TOOLTIP, HyperlinkSpec, RefusalKind, Result, Sheet, encode,
    refused, u16_at,
};
use crate::cell_values::Reference;
use crate::hyperlinks::{Hyperlink, parse_hlink_record, parse_tooltip};

fn invalid(message: &'static str) -> Error {
    refused(RefusalKind::InvalidValue, message)
}

fn missing_link(field: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        RefusalKind::UnsupportedProperty,
        field,
        "a tooltip or display text needs a link on the cell",
    ))
}

fn validate_link_text(value: &str) -> Result<()> {
    if value.chars().any(char::is_control)
        || value.trim() != value
        || value.encode_utf16().count() > 2048
    {
        return Err(invalid(
            "the link contains control characters, outer whitespace or exceeds 2048 UTF-16 units",
        ));
    }
    Ok(())
}

impl super::super::PictureFormat {
    /// Check a new external click target without resolving it.
    ///
    /// # Errors
    /// Refuses internal destinations, unsafe schemes and invalid hyperlink text.
    pub fn validate_hyperlink(value: &str) -> Result<()> {
        validate_link_text(value)?;
        if value.starts_with('#') || (!value.contains(':') && value.contains('!')) {
            return Err(refused(
                RefusalKind::UnsupportedProperty,
                "a picture hyperlink needs an external target",
            ));
        }
        if value.contains(['\u{fffe}', '\u{ffff}'])
            || value.split_once(':').is_some_and(|(scheme, _)| {
                ["javascript", "vbscript", "data", "file"]
                    .iter()
                    .any(|s| scheme.eq_ignore_ascii_case(s))
            })
        {
            return Err(invalid(
                "the picture link contains an invalid character or disallowed scheme",
            ));
        }
        Ok(())
    }
}

fn ambiguous() -> Error {
    refused(
        RefusalKind::UnsupportedTarget,
        "a cell hyperlink edit requires a unique single-cell HLink and matching tooltip",
    )
}

struct Slot {
    start: usize,
    end: usize,
    link: Hyperlink,
    tooltip: Option<String>,
}

impl Edit {
    fn cell_link_slot(&self, layout: &Sheet, area: Area) -> Result<Option<Slot>> {
        let limits = self.base.raw_record_limits()?;
        let mut slot = None;
        for (start, record) in layout.tail() {
            if record.kind != HLINK {
                continue;
            }
            let bytes = record.payload(&self.stream);
            if bytes.len() < 8 {
                return Err(ambiguous());
            }
            let range = Area::new(
                u16_at(bytes, 0),
                u16_at(bytes, 4),
                u16_at(bytes, 2),
                u16_at(bytes, 6),
            );
            if !range.overlaps(area) {
                continue;
            }
            if range != area
                || slot.is_some()
                || crate::hyperlinks::target_less_flags(bytes).is_some()
            {
                return Err(ambiguous());
            }
            let link = parse_hlink_record(bytes, &limits)?;
            let tooltip = if let Some(next) = layout
                .records
                .get(start + 1)
                .filter(|r| r.kind == HLINK_TOOLTIP)
            {
                let (reference, text) = parse_tooltip(next.payload(&self.stream), &limits)?;
                if reference != link.range() {
                    return Err(ambiguous());
                }
                Some(text)
            } else {
                None
            };
            let end = start + 1 + usize::from(tooltip.is_some());
            if layout
                .records
                .get(end)
                .is_some_and(|r| matches!(r.kind, HLINK_TOOLTIP | super::stream::CONTINUE))
            {
                return Err(ambiguous());
            }
            slot = Some(Slot {
                start,
                end,
                link,
                tooltip,
            });
        }
        Ok(slot)
    }

    /// Set a single cell's link or tooltip, preserving the cell value and XF.
    /// A target starting with `#` names a location in the workbook. External
    /// targets may use HTTP, HTTPS or mailto. Omit a field to retain it and
    /// supply an empty string to remove the link or its tooltip.
    ///
    /// # Errors
    ///
    /// Refuses overlapping or ranged links, invalid strings, a tooltip without
    /// a link and target replacements that would discard moniker metadata.
    pub fn set_cell_link(
        &mut self,
        sheet: usize,
        cell: Reference,
        target: Option<&str>,
        tooltip: Option<&str>,
    ) -> Result<()> {
        self.set_cell_hyperlink(sheet, cell, target, tooltip, None)
    }

    /// Set a cell link, including its optional display label. An empty label clears it.
    ///
    /// # Errors
    ///
    /// As for [`Self::set_cell_link`]. A label requires a link.
    pub fn set_cell_hyperlink(
        &mut self,
        sheet: usize,
        cell: Reference,
        target: Option<&str>,
        tooltip: Option<&str>,
        display: Option<&str>,
    ) -> Result<()> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let area = Area::cell(cell.row(), cell.column().into());
        let slot = self.cell_link_slot(&layout, area)?;
        let current = slot.as_ref().map(|s| &s.link);
        let original_tip = slot.as_ref().and_then(|s| s.tooltip.as_deref());
        let tip = tooltip.or(original_tip).filter(|t| !t.is_empty());
        if tip.is_some_and(|t| t.contains('\0') || t.encode_utf16().count() > 255) {
            return Err(invalid(
                "a hyperlink tooltip holds at most 255 characters without NUL",
            ));
        }
        let operations = self.next_operation()?;
        let removal = target == Some("");
        if (removal || (target.is_none() && current.is_none()))
            && tooltip.is_some_and(|v| !v.is_empty())
        {
            return Err(missing_link("tooltip"));
        }
        if (removal || (target.is_none() && current.is_none()))
            && display.is_some_and(|s| !s.is_empty())
        {
            return Err(missing_link("display"));
        }
        let mut spec = HyperlinkSpec {
            area,
            url: current
                .and_then(|h| h.moniker().and(h.address()))
                .map(str::to_owned),
            location: current.and_then(Hyperlink::location).map(str::to_owned),
            display: current.and_then(Hyperlink::display_name).map(str::to_owned),
            tooltip: None,
        };
        let address = match (&spec.url, &spec.location) {
            (Some(url), Some(location)) => Some(format!("{url}#{location}")),
            (Some(url), None) => Some(url.clone()),
            (None, Some(location)) if current.is_some_and(|h| h.moniker().is_none()) => {
                Some(format!("#{location}"))
            },
            _ => None,
        };
        let label = display.filter(|s| !s.is_empty());
        let change_display = display.is_some() && label != spec.display.as_deref();
        if removal {
            if let Some(slot) = slot {
                self.replace(&layout, slot.start, slot.end, &[])?;
            }
        } else if change_display || target.is_some_and(|s| Some(s) != address.as_deref()) {
            let replacement = if let Some(value) = target.filter(|s| Some(*s) != address.as_deref())
            {
                validate_link_text(value)?;
                let file_path = match value.split_once(':') {
                    Some((drive, rest)) => {
                        drive.len() == 1
                            && drive.as_bytes()[0].is_ascii_alphabetic()
                            && rest.starts_with(['/', '\\'])
                    },
                    None => !value.starts_with('#') && !value.contains('!'),
                };
                if file_path {
                    return Err(Error::Refused(litchi_core::edit::Refusal::new(
                        RefusalKind::UnsupportedProperty,
                        "link",
                        "a file path needs a BIFF file moniker",
                    )));
                }
                let (url, location) =
                    if let Some(place) = value.strip_prefix('#').filter(|p| !p.is_empty()) {
                        (None, Some(place))
                    } else {
                        let (scheme, rest) = value.split_once(':').ok_or_else(|| {
                            invalid("use #Sheet!A1, HTTP, HTTPS or mailto for a cell link")
                        })?;
                        if !match scheme.to_ascii_lowercase().as_str() {
                            "https" | "http" => rest
                                .strip_prefix("//")
                                .is_some_and(|s| !s.is_empty() && !s.starts_with('/')),
                            "mailto" => !rest.is_empty(),
                            _ => false,
                        } {
                            return Err(invalid("the cell link does not have an allowed target"));
                        }
                        (Some(value), None)
                    };
                Some((url, location))
            } else {
                None
            };
            if let Some(old) = &slot {
                let before = encode::hyperlink(&spec).map_err(|_| ambiguous())?;
                if before != layout.records[old.start].bytes(&self.stream) {
                    return Err(refused(
                        RefusalKind::UnsupportedContent,
                        "the existing moniker carries fields a cell link cannot replace",
                    ));
                }
            }
            if let Some((url, location)) = replacement {
                spec.url = url.map(str::to_owned);
                spec.location = location.map(str::to_owned);
            }
            if change_display {
                spec.display = label.map(str::to_owned);
            }
            spec.tooltip = tip.map(str::to_owned);
            let bytes =
                encode::hyperlink(&spec).map_err(|_| invalid("the hyperlink cannot be encoded"))?;
            if let Some(old) = slot {
                self.replace(&layout, old.start, old.end, &bytes)?;
            } else {
                self.insert(&layout, layout.hyperlinks_insert(), &bytes)?;
            }
        } else if let Some(old) = &slot
            && tip != original_tip
        {
            // A screen tip is independent of the moniker. Even an opaque
            // moniker retains its complete original HLink record.
            let bytes = tip
                .map(|t| encode::hyperlink_tooltip(area, t))
                .transpose()?
                .unwrap_or_default();
            self.replace(&layout, old.start + 1, old.end, &bytes)?;
        }
        self.operations = operations;
        Ok(())
    }
}

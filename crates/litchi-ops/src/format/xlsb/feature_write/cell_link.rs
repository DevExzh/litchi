//! Hyperlinks assigned by a cell add or set.

use super::{
    Code, Commit, Error, FileFormat, Nav, Props, Result, SemanticLimits, TargetArg, Xlsb, authored,
    invalid, link_target, xlsb,
};

impl Xlsb {
    pub(in crate::format::xlsb) fn try_set_cell_link(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        if !props
            .iter()
            .any(|(k, _)| cell_link_key(k.as_str()).is_some())
        {
            return Ok(None);
        }
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let Some(last) = path.path().steps().last() else {
            return Ok(None);
        };
        if litchi_sheet::Cell::from_a1(last.name()).is_err() {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Some((col, row)) = node.cell() else {
            return Ok(None);
        };
        let sheet = node.sheet_position();
        let mut rest = Props::new();
        let mut target_value = None;
        let mut tooltip = None;
        let mut display = None;
        for (key, v) in props.iter() {
            let Some(kind) = cell_link_key(key.as_str()) else {
                rest.push(key.reborrow(), v.reborrow());
                continue;
            };
            let value = match v {
                crate::props::PropValue::Null => None,
                v => Some(
                    v.as_text()
                        .ok_or_else(|| invalid(kind, "expected text or null"))?
                        .to_owned(),
                ),
            };
            let slot = match kind {
                "link" => &mut target_value,
                "display" => &mut display,
                _ => &mut tooltip,
            };
            if slot.replace(value).is_some() {
                return Err(invalid(kind, "duplicate hyperlink property"));
            }
        }
        let (middle, prior) = self.apply_other_properties(target, &rest, limits)?;
        let last = middle.edit_feature(
            limits.max_snapshot_bytes(),
            &mut |edit: &mut xlsb::hyperlinks::edit::Edit| {
                let links = edit.hyperlinks(sheet)?;
                let current = links.iter().enumerate().find(|(_, l)| {
                    l.row_first <= row
                        && row <= l.row_last
                        && l.col_first <= col
                        && col <= l.col_last
                });
                let clear = target_value.as_ref().is_some_and(|value| {
                    value
                        .as_ref()
                        .is_none_or(|s| s.is_empty() || s.eq_ignore_ascii_case("none"))
                });
                if display.is_some() {
                    if clear || (current.is_none() && target_value.is_none()) {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "display text needs a link on the cell",
                        )
                        .with_property_wire("display")
                        .with_format(FileFormat::Xlsb));
                    }
                    if current.is_some_and(|(_, link)| {
                        link.row_first != link.row_last || link.col_first != link.col_last
                    }) {
                        return Err(invalid(
                            "display",
                            "edit a multi-cell link through its hyperlink path",
                        ));
                    }
                }
                if clear {
                    if let Some((i, _)) = current {
                        edit.remove(sheet, i)?;
                    }
                } else {
                    let mut link = current.map(|(_, l)| l.clone()).unwrap_or_else(|| {
                        xlsb::hyperlinks::Hyperlink::new(row, row, col, col, String::new())
                    });
                    if let Some(Some(target)) = &target_value {
                        (link.location, link.target) = link_target("link", target)?;
                    }
                    if let Some(tooltip) = &tooltip {
                        link.tooltip.clone_from(tooltip);
                    }
                    if let Some(display) = &display {
                        link.display = display.clone().filter(|text| !text.is_empty());
                    }
                    if link.location.is_none() && link.target.is_none() {
                        return Err(invalid("tooltip", "a tooltip requires a hyperlink target"));
                    }
                    match current {
                        Some((i, _)) => {
                            edit.set(sheet, i, link).map_err(authored)?;
                        },
                        None => {
                            edit.add(sheet, link).map_err(authored)?;
                        },
                    }
                }
                Ok(())
            },
        )?;
        self.combine(prior, last, limits).map(Some)
    }
}

pub(in crate::format::xlsb) fn cell_link_key(key: &str) -> Option<&'static str> {
    if ["link", "url"].iter().any(|v| key.eq_ignore_ascii_case(v)) {
        Some("link")
    } else if ["tooltip", "screentip"]
        .iter()
        .any(|v| key.eq_ignore_ascii_case(v))
    {
        Some("tooltip")
    } else if key.eq_ignore_ascii_case("display") {
        Some("display")
    } else {
        None
    }
}

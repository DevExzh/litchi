//! The selected sheet's hyperlink ranges and targets shared across cell reads.

use crate::error::Result;
use crate::node::{Value, spec::PropSpec};
use crate::value::ValueType;
use litchi_sheet::{Cell, Rect};
use std::borrow::Cow;
use std::sync::{Arc, Mutex};

pub(crate) const PROPS: &[PropSpec] = &[
    PropSpec::new("link", ValueType::Text),
    PropSpec::new("tooltip", ValueType::Text),
    PropSpec::new("richtext", ValueType::Bool),
];

#[derive(Clone, Default)]
pub(crate) struct CellInfo {
    pub(crate) link: Option<String>,
    pub(crate) tooltip: Option<String>,
    pub(crate) rich: bool,
}
impl CellInfo {
    pub(crate) fn new(url: Option<&str>, location: Option<&str>, tooltip: Option<&str>) -> Self {
        let link = match (url, location) {
            (Some(url), Some(location)) => Some(format!("{url}#{location}")),
            (Some(url), None) => Some(url.to_owned()),
            (None, Some(location)) => Some(format!("#{location}")),
            _ => None,
        };
        Self {
            link,
            tooltip: tooltip.map(str::to_owned),
            rich: false,
        }
    }
    pub(crate) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "link" => self.link.clone().map(|v| Value::Text(Cow::Owned(v))),
            "tooltip" => self.tooltip.clone().map(|v| Value::Text(Cow::Owned(v))),
            "richtext" => self.rich.then_some(Value::Bool(true)),
            _ => None,
        }
    }
}

struct RangeLink {
    rect: Rect,
    info: CellInfo,
    last_row: u32,
}

#[derive(Default)]
pub(crate) struct Links(Mutex<Option<(usize, Arc<[RangeLink]>)>>);
impl Links {
    pub(crate) fn at(
        &self,
        sheet: usize,
        at: Cell,
        read: impl FnOnce() -> Result<Vec<(Rect, CellInfo)>>,
    ) -> Result<CellInfo> {
        let cached = self
            .0
            .lock()
            .unwrap_or_else(|p| p.into_inner())
            .as_ref()
            .filter(|(pos, _)| *pos == sheet)
            .map(|(_, r)| Arc::clone(r));
        let ranges = match cached {
            Some(ranges) => ranges,
            None => {
                let mut items = read()?;
                litchi_core::sort::by_key(&mut items, |(r, _)| r.start());
                let mut last_row = 0;
                let ranges: Arc<[_]> = items
                    .into_iter()
                    .map(|(rect, info)| {
                        last_row = last_row.max(rect.end().0);
                        RangeLink {
                            rect,
                            info,
                            last_row,
                        }
                    })
                    .collect();
                *self.0.lock().unwrap_or_else(|p| p.into_inner()) =
                    Some((sheet, Arc::clone(&ranges)));
                ranges
            },
        };
        let begin = ranges.partition_point(|item| item.last_row <= at.row().get());
        Ok(ranges[begin..]
            .iter()
            .take_while(|item| item.rect.start() <= at)
            .find(|item| item.rect.contains(at))
            .map(|item| item.info.clone())
            .unwrap_or_default())
    }
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
/// Unsafe link schemes OfficeCLI refuses.
fn check_url(key: &'static str, url: &str, format: litchi_core::FileFormat) -> Result<()> {
    let lower = url.trim().to_ascii_lowercase();
    if ["javascript:", "vbscript:", "data:", "file:"]
        .iter()
        .any(|scheme| lower.starts_with(scheme))
    {
        return Err(
            crate::Error::new(crate::Code::InvalidValue, "the link scheme is not allowed")
                .with_property_wire(key)
                .with_format(format),
        );
    }
    Ok(())
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
/// A link value as (location, external target): `#Sheet!A1` and `Sheet!A1`
/// are internal, anything else an external target.
pub(crate) fn target(
    key: &'static str,
    value: &str,
    format: litchi_core::FileFormat,
) -> Result<(Option<String>, Option<String>)> {
    if let Some(location) = value.strip_prefix('#') {
        return Ok((Some(location.to_owned()), None));
    }
    if !value.contains("://") && !value.contains(':') && value.contains('!') {
        return Ok((Some(value.to_owned()), None));
    }
    check_url(key, value, format)?;
    Ok((None, Some(value.to_owned())))
}

//! Translate Excel line levels and title ranges to nested ODF groups.

use super::{Changes, Code, Error, Ods, Result, Target, Value, feature_write};
use litchi_ods::advanced::sheet_features::{column_letters, layout::Bands};
use std::ops::Range;

fn range(s: &str, rows: bool) -> Option<Range<u32>> {
    let (left, right) = s.split_once(':')?;
    let line = |key: &str| {
        let key = key.strip_prefix('$').unwrap_or(key);
        if rows {
            let n = key.parse::<u32>().ok()?.checked_sub(1)?;
            (n < 1_048_576 && key.bytes().all(|b| b.is_ascii_digit())).then_some(n)
        } else {
            if !key.bytes().all(|b| b.is_ascii_alphabetic()) {
                return None;
            }
            feature_write::parse_cell(&format!("{key}1")).map(|(_, col)| col)
        }
    };
    let band = line(left)?..line(right)? + 1;
    (!band.is_empty()).then_some(band)
}

fn label(band: &Range<u32>, rows: bool) -> String {
    if rows {
        format!("{}:{}", band.start + 1, band.end)
    } else {
        format!(
            "{}:{}",
            column_letters(band.start),
            column_letters(band.end - 1)
        )
    }
}

pub(super) fn value(bands: &Bands, rows: bool, groups: bool) -> Option<Value<'static>> {
    let text = if groups {
        if bands.groups.is_empty() {
            return None;
        }
        let mut out = String::new();
        for (band, collapsed) in &bands.groups {
            if band.is_empty() {
                return None;
            }
            if !out.is_empty() {
                out.push(',');
            }
            out.push_str(&label(band, rows));
            if *collapsed {
                out.push('!');
            }
        }
        out
    } else {
        label(bands.titles.as_ref().filter(|r| !r.is_empty())?, rows)
    };
    Some(Value::Text(text.into()))
}

impl Changes<'_> {
    pub(super) fn set_bands(
        &mut self,
        file: &Ods,
        sheet: usize,
        rows: bool,
        groups: bool,
        text: &str,
    ) -> Result<()> {
        let bands = self.bands[usize::from(rows)].get_or_insert_with(|| {
            file.layout_index()
                .and_then(|i| i.bands(sheet, rows))
                .cloned()
                .unwrap_or_default()
        });
        let parse = |s| {
            range(s, rows).ok_or_else(|| {
                Error::new(
                    Code::InvalidValue,
                    "expected a row band like 1:3 or a column band like A:C",
                )
            })
        };
        let clear = text.eq_ignore_ascii_case("none") || text.is_empty();
        if groups {
            bands.groups.clear();
            if !clear {
                for token in text.split(',') {
                    let collapsed = token.ends_with('!');
                    bands
                        .groups
                        .push((parse(token.strip_suffix('!').unwrap_or(token))?, collapsed));
                }
            }
            if !bands.groups_valid(rows) {
                return Err(Error::new(
                    Code::InvalidValue,
                    "invalid ODS group extent or nesting",
                ));
            }
        } else {
            bands.titles = if clear { None } else { Some(parse(text)?) };
        }
        Ok(())
    }

    pub(super) fn resolve_bands(&mut self, file: &Ods, sheet: usize, target: Target) -> Result<()> {
        if let Target::Row(at) | Target::Column(at) = target
            && (self.level.is_some() || self.collapsed.is_some())
        {
            let rows = matches!(target, Target::Row(_));
            let mut bands = file
                .layout_index()
                .and_then(|i| i.bands(sheet, rows))
                .cloned()
                .unwrap_or_default();
            bands
                .set_line(at, self.level, self.collapsed)
                .map_err(|_| {
                    super::unsupported(
                        self.names[5].unwrap_or("collapsed"),
                        "collapsed requires a group at or immediately before the line",
                    )
                })?;
            self.bands[usize::from(rows)] = Some(bands);
        }
        for (axis, updated) in self.bands.iter_mut().enumerate() {
            if let Some(bands) = updated
                && file
                    .layout_index()
                    .and_then(|i| i.bands(sheet, axis == 1))
                    .map_or_else(|| bands == &Bands::default(), |b| b == bands)
            {
                *updated = None;
            }
        }
        Ok(())
    }
}

impl super::super::node::Node<'_> {
    pub(crate) fn omitted_filter(&self) -> bool {
        self.file().layout_index().is_some_and(|idx| {
            self.sheet()
                .is_ok_and(|sheet| idx.auto_filter(&sheet.name).1)
        })
    }

    pub(crate) fn dump_bands(&self, skipped: &mut bool) -> Option<(crate::Props<'static>, usize)> {
        let mut props = crate::Props::new();
        let sheet = self.sheet_position() as usize;
        let layout = self.file().layout_index()?;
        for (rows, title, groups) in [
            (true, "printTitleRows", "rowGroups"),
            (false, "printTitleCols", "colGroups"),
        ] {
            let Some(bands) = layout.bands(sheet, rows) else {
                continue;
            };
            if !bands.groups_valid(rows) {
                *skipped = true;
                continue;
            }
            if bands.titles.as_ref().is_some_and(|r| r.is_empty()) {
                *skipped = true;
            }
            for (name, group) in [(title, false), (groups, true)] {
                if let Some(Value::Text(text)) = value(bands, rows, group) {
                    props.push(crate::Key::wire(name), text.into_owned());
                }
            }
        }
        if let Some(rect) = layout.auto_filter(&self.sheet().ok()?.name).0 {
            props.push(
                crate::Key::wire("autoFilter"),
                super::features::rect_label(rect),
            );
        }
        let bytes = if props.is_empty() {
            0
        } else {
            self.file().format_xml().ok()?.len()
        };
        Some((props, bytes))
    }
}

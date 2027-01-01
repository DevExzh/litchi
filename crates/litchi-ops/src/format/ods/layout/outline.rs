//! Translate Excel line levels and title ranges to nested ODF groups.

use super::{Changes, Code, Error, Ods, Result, Target, Value, feature_write};
use litchi_ods::advanced::sheet_features::{column_letters, layout::Bands};
use std::{fmt::Write as _, ops::Range};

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

fn label(out: &mut String, band: &Range<u32>, rows: bool) -> std::fmt::Result {
    if rows {
        write!(out, "{}:{}", band.start + 1, band.end)
    } else {
        write!(
            out,
            "{}:{}",
            column_letters(band.start),
            column_letters(band.end - 1)
        )
    }
}

pub(super) fn value(bands: &Bands, rows: bool, groups: bool) -> Option<Value<'static>> {
    let mut out = String::new();
    if groups {
        if bands.groups.is_empty() {
            return None;
        }
        for (band, collapsed) in &bands.groups {
            if band.is_empty() {
                return None;
            }
            if !out.is_empty() {
                out.push(',');
            }
            label(&mut out, band, rows).ok()?;
            if *collapsed {
                out.push('!');
            }
        }
    } else {
        label(
            &mut out,
            bands.titles.as_ref().filter(|r| !r.is_empty())?,
            rows,
        )
        .ok()?;
    }
    Some(Value::Text(out.into()))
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
            self.titles[usize::from(rows)].clone_from(&bands.titles);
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
        // The name combines both axes, even when only one was addressed.
        if self.names[11].is_some() || self.names[12].is_some() {
            for (axis, title) in self.titles.iter_mut().enumerate() {
                if self.names[12 - axis].is_none() {
                    *title = file
                        .layout_index()
                        .and_then(|i| i.bands(sheet, axis == 1))
                        .and_then(|b| b.titles.clone());
                }
            }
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
    pub(crate) fn has_validations(&self) -> bool {
        self.file()
            .layout_index()
            .is_some_and(|index| index.has_validations(self.sheet_position() as usize))
    }

    pub(crate) fn has_conditional_formats(&self) -> bool {
        let Some(layout) = self.file().layout_index() else {
            return false;
        };
        let index = self.sheet_position() as usize;
        let (declared, maps) = layout.conditional_formats(index);
        if declared || !maps || !self.file().maps_allowed() {
            return declared;
        }
        let mapped = |name: &str| {
            self.file()
                .cell_formats(name)
                .and_then(|styles| styles.resolve(name))
                .is_some_and(|s| s.has_maps())
        };
        self.sheet().is_ok_and(|sheet| {
            sheet.rows.iter().any(|row| {
                let mut col = 0;
                row.cells.iter().any(|cell| {
                    let mut at = col;
                    col += cell.repeat();
                    if let Some(style) = cell
                        .style_name
                        .as_deref()
                        .or(row.default_cell_style_name.as_deref())
                    {
                        return mapped(style);
                    }
                    while at < col {
                        if self
                            .file()
                            .column_default(index, at)
                            .ok()
                            .flatten()
                            .is_some_and(mapped)
                        {
                            return true;
                        }
                        at = layout.next_column_boundary(index, at);
                    }
                    false
                })
            })
        })
    }

    pub(crate) fn dump_bands(
        &self,
        skipped: &mut bool,
        omitted_filter: &mut bool,
        xml_bytes: &mut usize,
    ) -> Option<crate::Props<'static>> {
        let mut props = crate::Props::new();
        let sheet = self.sheet_position() as usize;
        if let Some(view) = self.file().calc_view() {
            let name = &self.sheet().ok()?.name;
            for (i, key) in [(1, "zoom"), (2, "gridlines"), (4, "freeze")] {
                let wire = crate::Key::wire(key);
                match super::settings::sheet_value(view, name, i) {
                    Some(Value::Int(n)) => props.push(wire, n.to_string()),
                    Some(Value::Bool(b)) => props.push(wire, b),
                    Some(Value::Text(cell)) => props.push(wire, cell.into_owned()),
                    _ => continue,
                };
            }
        }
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
        let (filter, complex) = layout.auto_filter(&self.sheet().ok()?.name);
        *omitted_filter = complex;
        if let Some(rect) = filter {
            props.push(
                crate::Key::wire("autoFilter"),
                super::features::rect_label(rect),
            );
        }
        if !props.is_empty() && *xml_bytes == 0 {
            *xml_bytes = self.file().format_xml().ok()?.len();
        }
        Some(props)
    }
}

impl Ods {
    pub(crate) fn has_print_titles(&self, name: &str) -> bool {
        let Some(index) = self
            .worksheets()
            .ok()
            .and_then(|sheets| sheets.iter().position(|s| s.name == name))
        else {
            return false;
        };
        self.layout_index().is_some_and(|layout| {
            [true, false].iter().any(|&rows| {
                layout
                    .bands(index, rows)
                    .is_some_and(|bands| bands.titles.is_some())
            })
        })
    }
}

//! A worksheet lists members in record order. Display properties belong to the
//! group, while only the selected member owns its source and destination.

use super::{
    Code, Color, Commit, Data, Feature, FileFormat, Operation, Path, Props, Result, Xlsb, authored,
    error, feature_path, invalid, native,
};
use crate::format::workbook::objects::{
    sparkline::{self, Change},
    sparkline_type,
};
use crate::node::Value;
use crate::value::{Base, ThemeSlot};
use litchi_xlsb::sparkline::{
    self as binary, ColorType, Colors, EmptyCells, Group, Groups, Location, Options, Sparkline,
    SparklineType,
};

static FLAGS: [Options; 8] = [
    Options::MARKERS,
    Options::HIGH,
    Options::LOW,
    Options::FIRST,
    Options::LAST,
    Options::NEGATIVE,
    Options::AXIS,
    Options::RIGHT_TO_LEFT,
];

fn slots(c: Colors) -> [binary::Color; 7] {
    [
        c.series(),
        c.negative(),
        c.markers(),
        c.first(),
        c.last(),
        c.high(),
        c.low(),
    ]
}

fn display(c: binary::Color) -> Option<Color> {
    let color = match c.color_type() {
        ColorType::Theme => Color::theme(ThemeSlot::from_index(c.index().into())?),
        ColorType::Rgb => {
            let [r, g, b, a] = c.rgba();
            Color::rgba(r, g, b, a)
        },
        ColorType::Palette => return None,
    };
    color.with_spreadsheet_tint(f64::from(c.tint()) / if c.tint() < 0 { 32768.0 } else { 32767.0 })
}

pub(in crate::format::xlsb) fn value(g: &Group, i: usize) -> Option<Value<'_>> {
    Some(match i {
        1 => Value::Text(sparkline_type(g.kind()).into()),
        3 => Value::Number(g.line_weight()),
        4 => Value::Token(match g.empty_cells() {
            EmptyCells::Zero => "zero",
            EmptyCells::Gap => "gap",
            EmptyCells::Span => "span",
        }),
        5..=12 => Value::Bool(g.options().contains(FLAGS[i - 5])),
        13 => Value::Bool(g.date_axis()),
        14..=20 => Value::Color(display(slots(g.colors())[i - 14])?),
        _ => return None,
    })
}

fn invalid_group(e: binary::Error) -> crate::error::Error {
    match e {
        binary::Error::Value { reason, .. } => error(Code::InvalidValue, reason),
        _ => native(litchi_xlsb::package::PackageError::Sparkline(e)),
    }
}

fn color(v: Color) -> Result<binary::Color> {
    let t = v.spreadsheet_tint().unwrap_or_default();
    let tint = (t * if t < 0.0 { 32768.0 } else { 32767.0 }).round() as i16;
    match v.base() {
        Base::Rgb(rgb) => Ok(binary::Color::rgb(
            rgb.red(),
            rgb.green(),
            rgb.blue(),
            rgb.alpha(),
            tint,
        )),
        Base::Theme(slot) => binary::Color::theme(slot.index() as u8, tint).map_err(invalid_group),
        _ => Err(invalid("color", "expected an RGB or theme color")),
    }
}

// BIFF12 requires all eight colors, including the axis and inactive markers.
fn defaults() -> Colors {
    let series = binary::Color::rgb(0x44, 0x72, 0xc4, 255, 0);
    let point = binary::Color::rgb(0xd0, 0, 0, 255, 0);
    Colors::new(
        series,
        point,
        binary::Color::rgb(0, 0, 0, 255, 0),
        point,
        point,
        point,
        point,
        point,
    )
}

fn format_group(group: Group, c: Change) -> Result<Group> {
    let mut options = group.options();
    for (&flag, change) in FLAGS.iter().zip(c.flags) {
        if let Some(value) = change {
            options.set(flag, value.unwrap_or(false));
        }
    }
    let mut colors = slots(group.colors());
    for (i, change) in c.colors.into_iter().enumerate() {
        if let Some(value) = change {
            colors[i] = match value {
                // Keep ignored RGB/index bytes and the full tint behind a rounded display value.
                Some(v)
                    if display(colors[i]).is_some_and(|old| old.to_string() == v.to_string()) =>
                {
                    continue;
                },
                Some(v) => color(v)?,
                None => slots(defaults())[i],
            };
        }
    }
    let [series, negative, markers, first, last, high, low] = colors;
    let colors = Colors::new(
        series,
        negative,
        group.colors().axis(),
        markers,
        first,
        last,
        high,
        low,
    );
    let kind = c
        .kind
        .map_or(group.kind(), |v| v.unwrap_or(SparklineType::Line));
    let mode = c
        .empty_cells
        .map_or(group.empty_cells(), |v| v.unwrap_or(EmptyCells::Zero));
    let date = c.flags[8].map_or(group.date_axis(), |v| v.unwrap_or(false));
    // [MS-XLSB] 2.4.228 identifies the date source in FRTHeader. Preserve
    // existing flags, including a producer's flag without a date formula.
    if date && !group.date_axis() && group.date_formula().is_none() {
        return Err(invalid(
            "dateAxis",
            "enabling a sparkline date axis requires an existing date range",
        ));
    }
    let weight = c
        .line_weight
        .map_or(group.line_weight(), |v| v.unwrap_or(0.75));
    group
        .with_appearance(kind, colors)
        .with_empty_cells(mode)
        .with_date_axis_enabled(date)
        .with_options(options)
        .and_then(|g| g.with_line_weight(weight))
        .map_err(invalid_group)
}

impl Xlsb {
    fn source_range(
        &self,
        edit: &mut binary::edit::Edit,
        sheet: usize,
        raw: &str,
    ) -> Result<binary::Formula> {
        let bad = || {
            invalid(
                "dataRange",
                "expected a single row or column on an existing worksheet",
            )
        };
        let (source, area) = if let Some((name, area)) = raw.rsplit_once('!') {
            litchi_sheet::formula::text::parse(raw).map_err(|_| bad())?;
            let decoded = name
                .strip_prefix('\'')
                .and_then(|s| s.strip_suffix('\''))
                .map(|s| s.replace("''", "'"));
            let name = decoded.as_deref().unwrap_or(name);
            let catalog = self.catalog()?;
            let tab = catalog
                .select(name)?
                .filter(|t| t.kind().is_worksheet())
                .ok_or_else(bad)?;
            (tab.position().get(), area)
        } else {
            (sheet, raw)
        };
        edit.data_range(source, area).map_err(|e| match e {
            litchi_xlsb::package::PackageError::InvalidFormula(_)
            | litchi_xlsb::package::PackageError::Sparkline(binary::Error::Value { .. }) => bad(),
            _ => authored(e),
        })
    }

    pub(super) fn sparkline(
        &self,
        sheet: usize,
        target: Option<&Feature>,
        props: Option<&Props<'_>>,
        maximum: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let op = if target.is_none() {
            Operation::Add
        } else {
            Operation::Set
        };
        let change = props
            .map(|p| sparkline::change(FileFormat::Xlsb, op, p))
            .transpose()?;
        let base = self.editor_for_write()?;
        let limits = base.semantic_limits().sparklines_value();
        let mut edit = base.edit_sparklines_with_options(
            binary::edit::EditOptions::default().max_snapshot_bytes(maximum),
        )?;
        let mut groups = edit
            .groups(sheet)?
            .map(Groups::into_vec)
            .unwrap_or_default();
        let mut start = 0;
        let mut selected = None;
        for (i, g) in groups.iter().enumerate() {
            let end = start + g.sparklines().len();
            if let Some(f) = target
                && (f.index as usize) < end
            {
                selected = Some((i, f.index as usize - start));
                break;
            }
            start = end;
        }
        let index = target.map_or(start, |f| f.index as usize);
        if target.is_some() && selected.is_none() {
            return Err(error(
                Code::PathNotFound,
                "the worksheet sparkline does not exist",
            ));
        }
        if let Some(c) = change {
            let old = selected.map(|(i, j)| &groups[i].sparklines()[j]);
            let at = if let Some(cell) = c.location {
                let row = cell.row().get();
                let col = cell.column().get();
                let matches =
                    |s: &Sparkline| s.location().row() == row && s.location().column() == col;
                if !old.is_some_and(matches)
                    && groups.iter().flat_map(Group::sparklines).any(matches)
                {
                    return Err(invalid(
                        "location",
                        "another sparkline occupies the destination",
                    ));
                }
                Location::with_state(
                    row,
                    col,
                    old.map(|s| s.location().state()).unwrap_or_default(),
                )
                .map_err(invalid_group)?
            } else {
                old.ok_or_else(|| invalid("location", "a sparkline requires location"))?
                    .location()
            };
            let current = target.and_then(|f| match &f.data {
                Data::Sparkline { data, .. } => data.as_deref(),
                _ => None,
            });
            let formula =
                if let Some(data) = c.data_range.as_deref().filter(|v| Some(*v) != current) {
                    Some(self.source_range(&mut edit, sheet, data)?)
                } else {
                    old.ok_or_else(|| invalid("dataRange", "a sparkline requires dataRange"))?
                        .formula()
                        .cloned()
                };
            let item = Sparkline::new(at, formula);
            if let Some((i, j)) = selected {
                let group = groups.remove(i);
                let mut items = group.sparklines().to_vec();
                items[j] = item;
                groups.insert(
                    i,
                    format_group(
                        group
                            .with_sparklines(items, limits)
                            .map_err(invalid_group)?,
                        c,
                    )?,
                );
            } else {
                let group = Group::new(SparklineType::Line, defaults(), vec![item], limits)
                    .and_then(|g| g.with_line_weight(0.75))
                    .map_err(invalid_group)?;
                groups.push(format_group(group, c)?);
            }
        } else if let Some((i, j)) = selected {
            let group = groups.remove(i);
            let mut items = group.sparklines().to_vec();
            items.remove(j);
            if !items.is_empty() {
                groups.insert(
                    i,
                    group
                        .with_sparklines(items, limits)
                        .map_err(invalid_group)?,
                );
            }
        }
        if groups.is_empty() {
            edit.remove(sheet)?;
        } else {
            edit.set(sheet, Groups::new(groups, limits).map_err(invalid_group)?)?;
        }
        Ok((
            self.publish(edit.commit()?, 1, maximum)?,
            feature_path(sheet, "sparkline", Some(index)),
        ))
    }
}

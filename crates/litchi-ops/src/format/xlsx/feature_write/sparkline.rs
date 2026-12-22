//! One node per member. Only location and dataRange belong to that member.

use super::{
    Arg, Code, Commit, Nav, Operation, Path, Predicate, Props, Result, SemanticLimits, TargetArg,
    Xlsx, admit, authored, error, feature_path, invalid, part_edit_options,
};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{
    Base, Color, ColorContext, ThemeSlot, Tokens,
    ValueType::{self, Bool, Number, Text, Token},
};
use litchi_xlsx::sheet::sparklines::{self, Change, EmptyCells, Group, SparklineType, Target};

static EMPTY: Tokens = Tokens::new("displayEmptyCellsAs", &["zero", "gap", "span"], &[]);
const COLOR: ValueType = ValueType::Color(ColorContext::Spreadsheet);

const fn entry(i: u8, name: &'static str, ty: ValueType) -> Entry<u8> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(i),
        clear: i != 0 && i != 2,
        constraint: Constraint::None,
    }
}

pub(crate) static TABLE: Table<u8, 21, 4> = Table::new(
    [
        entry(0, "location", Text),
        entry(1, "type", Text),
        entry(2, "dataRange", Text),
        entry(3, "lineWeight", Number),
        entry(4, "displayEmptyCellsAs", Token(&EMPTY)),
        entry(5, "markers", Bool),
        entry(6, "highPoint", Bool),
        entry(7, "lowPoint", Bool),
        entry(8, "firstPoint", Bool),
        entry(9, "lastPoint", Bool),
        entry(10, "negative", Bool),
        entry(11, "displayXAxis", Bool),
        entry(12, "rightToLeft", Bool),
        entry(13, "dateAxis", Bool),
        entry(14, "color", COLOR),
        entry(15, "negativeColor", COLOR),
        entry(16, "markersColor", COLOR),
        entry(17, "firstMarkerColor", COLOR),
        entry(18, "lastMarkerColor", COLOR),
        entry(19, "highMarkerColor", COLOR),
        entry(20, "lowMarkerColor", COLOR),
    ],
    [
        Alias {
            name: "cell",
            entry: 0,
        },
        Alias {
            name: "ref",
            entry: 0,
        },
        Alias {
            name: "data",
            entry: 2,
        },
        Alias {
            name: "range",
            entry: 2,
        },
    ],
);
pub(crate) static PROPS: &[PropSpec] = &TABLE.readable();

pub(crate) fn value(g: &Group, member: usize, i: usize) -> Option<Value<'_>> {
    let o = &g.options;
    let c = &g.colors;
    let item = &g.sparklines[member];
    Some(match i {
        0 => Value::Text(item.location.as_str().into()),
        1 => Value::Text(
            match g.sparkline_type {
                SparklineType::Line => "line",
                SparklineType::Column => "column",
                SparklineType::WinLoss => "winloss",
            }
            .into(),
        ),
        2 => Value::Text(item.data_range.as_str().into()),
        3 => Value::Number(o.line_weight.unwrap_or(0.75)),
        4 => Value::Token(match o.display_empty_cells_as {
            EmptyCells::Zero => "zero",
            EmptyCells::Gap => "gap",
            EmptyCells::Span => "span",
        }),
        5..=13 => Value::Bool(
            [
                o.markers,
                o.high,
                o.low,
                o.first,
                o.last,
                o.negative,
                o.display_x_axis,
                o.right_to_left,
                o.date_axis,
            ][i - 5],
        ),
        14..=20 => {
            let color = [
                &c.series,
                &c.negative,
                &c.markers,
                &c.first,
                &c.last,
                &c.high,
                &c.low,
            ][i - 14]
                .as_ref()?;
            let base = if let Some(theme) = color.theme {
                Color::theme(ThemeSlot::from_index(theme)?)
            } else {
                let [a, r, g, b] = u32::from_str_radix(&color.rgb, 16).ok()?.to_be_bytes();
                Color::rgba(r, g, b, a)
            };
            Value::Color(base.with_spreadsheet_tint(color.tint.unwrap_or(0.0))?)
        },
        _ => return None,
    })
}

fn change(operation: Operation, props: &Props<'_>) -> Result<Change> {
    let mut c = Change::default();
    if matches!(operation, Operation::Add) {
        c.series_color = Some(Some(sparklines::Color::new("FF4472C4".into())));
    }
    for (i, key, arg) in admit(&TABLE, operation, props)? {
        let clear = matches!(arg, Arg::Null);
        match i {
            0 => {
                c.location = Some(
                    litchi_sheet::Cell::from_a1(&arg.text().unwrap_or_default())
                        .map_err(|_| invalid(key, "expected one destination cell"))?,
                )
            },
            1 => {
                c.kind = Some(
                    match arg
                        .text()
                        .as_deref()
                        .map(str::to_ascii_lowercase)
                        .as_deref()
                    {
                        None => None,
                        Some("line") => Some(SparklineType::Line),
                        Some("column") => Some(SparklineType::Column),
                        Some("stacked" | "winloss" | "win-loss") => Some(SparklineType::WinLoss),
                        _ => return Err(invalid(key, "expected line, column or winloss")),
                    },
                )
            },
            2 => c.data_range = arg.text(),
            3 => c.line_weight = Some(if clear { None } else { Some(arg.number(key)?) }),
            4 => {
                c.empty_cells = Some(arg.text().map(|mode| match mode.as_str() {
                    "gap" => EmptyCells::Gap,
                    "span" => EmptyCells::Span,
                    _ => EmptyCells::Zero,
                }))
            },
            5..=13 => {
                *[
                    &mut c.markers,
                    &mut c.high,
                    &mut c.low,
                    &mut c.first,
                    &mut c.last,
                    &mut c.negative,
                    &mut c.display_x_axis,
                    &mut c.right_to_left,
                    &mut c.date_axis,
                ][usize::from(i - 5)] = Some((!clear).then_some(arg.flag()))
            },
            _ => {
                let color = if let Arg::Color(v) = arg {
                    let mut color = sparklines::Color::new(String::new());
                    match v.base() {
                        Base::Rgb(rgb) => {
                            color.rgb = format!(
                                "{:02X}{:02X}{:02X}{:02X}",
                                rgb.alpha(),
                                rgb.red(),
                                rgb.green(),
                                rgb.blue()
                            )
                        },
                        Base::Theme(slot) => color.theme = Some(slot.index()),
                        _ => return Err(invalid(key, "expected an RGB or theme color")),
                    }
                    color.tint = v.spreadsheet_tint().filter(|t| *t != 0.0);
                    Some(color)
                } else {
                    None
                };
                *[
                    &mut c.series_color,
                    &mut c.negative_color,
                    &mut c.markers_color,
                    &mut c.first_color,
                    &mut c.last_color,
                    &mut c.high_color,
                    &mut c.low_color,
                ][usize::from(i - 14)] = Some(color);
            },
        }
    }
    Ok(c)
}

impl Xlsx {
    // Resolve just the worksheet. The native editor locates the ordinal while
    // collecting physical spans so no feature listing walks the grid first.
    pub(super) fn try_sparkline(
        &self,
        target: &TargetArg<'_>,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let [sheet, step] = path.path().steps() else {
            return Ok(None);
        };
        if !path.is_absolute() || !step.name().eq_ignore_ascii_case("sparkline") {
            return Ok(None);
        }
        let target = match step.predicates() {
            [] => Target::At(0),
            [Predicate::Index(n)] => Target::At(n.get()),
            [Predicate::Last] => Target::Last,
            _ => return Ok(None),
        };
        crate::path::arg::validate(path)?;
        let parent = Path::from_steps([sheet.clone()]);
        let node = crate::path::resolve::get(&Nav::new(self), &parent.into())?;
        if !matches!(node.item(), super::Item::Sheet(_)) {
            return Ok(None);
        }
        self.sparkline(node.sheet_position(), target, props, limits)
            .map(|(commit, _)| Some(commit))
    }

    pub(super) fn sparkline(
        &self,
        sheet: usize,
        target: Target,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let op = if target == Target::Add {
            Operation::Add
        } else {
            Operation::Set
        };
        let change = props.map(|p| change(op, p)).transpose()?;
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let (native, index) = base
            .edit_sparkline(
                sheet,
                target,
                change.as_ref(),
                part_edit_options(&base, maximum),
            )
            .map_err(|e| match e {
                litchi_xlsx::Error::Refused(r)
                    if r.kind() == litchi_core::edit::RefusalKind::NotFound =>
                {
                    error(Code::PathNotFound, "the worksheet sparkline does not exist")
                },
                e => authored(e),
            })?;
        let changed = native.diagnostics().changed();
        let bytes = native.patch().retained_bytes();
        let commit =
            self.publish_with_limit(base, native.into_package(), changed, bytes, maximum)?;
        Ok((commit, feature_path(sheet, "sparkline", Some(index))))
    }
}

//! One node per member. Only location and dataRange belong to that member.

use super::{
    Code, Commit, Nav, Operation, Path, Predicate, Props, Result, SemanticLimits, TargetArg, Xlsx,
    authored, error, feature_path, invalid, part_edit_options,
};
use crate::format::workbook::objects::{sparkline, sparkline_type};
use crate::node::Value;
use crate::value::{Base, Color, ThemeSlot};
use litchi_xlsx::sheet::sparklines::{self, Change, EmptyCells, Group, Target};

pub(crate) fn value(g: &Group, member: usize, i: usize) -> Option<Value<'_>> {
    let o = &g.options;
    let c = &g.colors;
    let item = &g.sparklines[member];
    Some(match i {
        0 => Value::Text(item.location.as_str().into()),
        1 => Value::Text(sparkline_type(g.sparkline_type).into()),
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
    let c = sparkline::change(litchi_core::FileFormat::Xlsx, operation, props)?;
    let [
        markers,
        high,
        low,
        first,
        last,
        negative,
        display_x_axis,
        right_to_left,
        date_axis,
    ] = c.flags;
    let [
        series_color,
        negative_color,
        markers_color,
        first_color,
        last_color,
        high_color,
        low_color,
    ] = c.colors.map(|slot| slot.map(|color| color.map(xml_color)));
    Ok(Change {
        location: c.location,
        data_range: c.data_range,
        kind: c.kind,
        line_weight: c.line_weight,
        empty_cells: c.empty_cells,
        markers,
        high,
        low,
        first,
        last,
        negative,
        display_x_axis,
        right_to_left,
        date_axis,
        series_color: series_color.or_else(|| {
            matches!(operation, Operation::Add)
                .then(|| Some(sparklines::Color::new("FF4472C4".into())))
        }),
        negative_color,
        markers_color,
        first_color,
        last_color,
        high_color,
        low_color,
    })
}

fn xml_color(v: Color) -> sparklines::Color {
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
        _ => unreachable!("only RGB and theme colors are admitted"),
    }
    color.tint = v.spreadsheet_tint().filter(|t| *t != 0.0);
    color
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
                litchi_xlsx::Error::InvalidSparklineProperty { property, reason } => {
                    invalid(property, reason)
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

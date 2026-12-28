//! Creation and editing vocabulary for worksheet pivot reports.
use super::{ORDERS, PROPS, aggregate, display_name, value};
use crate::{
    Props,
    error::{Code, Error, Result},
    node::Value,
    value::Scalar,
};
use litchi_sheet::pivot::{
    Create, Display, Layout, Order, PivotFieldRole, Report, fields::Subtotal,
};
fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message)
}
fn invalid(key: &'static str, message: &'static str) -> Error {
    error(Code::InvalidValue, message).with_property_wire(key)
}
fn missing(key: &'static str, message: &'static str) -> Error {
    error(Code::MissingProperty, message).with_property_wire(key)
}
static ALIASES: &[(&str, usize)] = &[
    ("insertBlankRow", 12),
    ("insertBlankRows", 12),
    ("blankRow", 12),
    ("blankLine", 12),
    ("blankLines", 12),
    ("repeatItemLabels", 27),
    ("repeatAllLabels", 27),
    ("fillDownLabels", 27),
    ("src", 17),
    ("pos", 33),
    ("row", 18),
    ("rowField", 18),
    ("rowFields", 18),
    ("col", 19),
    ("column", 19),
    ("columns", 19),
    ("colField", 19),
    ("colFields", 19),
    ("columnField", 19),
    ("columnFields", 19),
    ("filter", 20),
    ("filterField", 20),
    ("filterFields", 20),
    ("value", 21),
    ("valueField", 21),
    ("valueFields", 21),
    ("columnGrandTotals", 8),
    ("bandedRows", 4),
    ("showColumnStripes", 5),
    ("bandedCols", 5),
    ("bandedColumns", 5),
    ("showColumnHeaders", 3),
];

pub(crate) fn index(key: &str, add: bool) -> Option<usize> {
    if let Some((_, i)) = ALIASES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(key))
    {
        return Some(*i);
    }
    PROPS.iter().position(|p| {
        (if add { p.access.add } else { p.access.set }) && p.name.eq_ignore_ascii_case(key)
    })
}

fn function(text: &str, key: &'static str) -> Result<Subtotal> {
    use Subtotal::*;
    static FUNCTIONS: &[Subtotal] = &[
        Sum, Count, CountNums, Min, Max, Product, Average, StdDev, StdDevP, Var, VarP,
    ];
    static NAMES: &[(&str, Subtotal)] = &[
        ("avg", Average),
        ("countNum", CountNums),
        ("std", StdDev),
        ("stdev", StdDev),
        ("stdp", StdDevP),
        ("stdevp", StdDevP),
        ("variance", Var),
    ];
    let text = text.trim();
    let same = |name: &str| name.eq_ignore_ascii_case(text);
    (NAMES.iter().find(|(name, _)| same(name)).map(|(_, f)| *f))
        .or_else(|| FUNCTIONS.iter().copied().find(|f| same(f.as_str())))
        .ok_or_else(|| invalid(key, "unknown pivot aggregate"))
}

fn display(part: &str) -> Option<Display> {
    use Display::*;
    static MODES: &[Display] = &[
        Normal,
        PercentOfTotal,
        PercentOfCol,
        PercentOfRow,
        RunningTotal,
        Index,
        Difference,
        PercentDifference,
    ];
    let part = part.trim().replace('_', "");
    if part.eq_ignore_ascii_case("percentOfColumn") {
        return Some(PercentOfCol);
    }
    MODES.iter().copied().find(|mode| {
        display_name(*mode).eq_ignore_ascii_case(&part) || mode.xml().eq_ignore_ascii_case(&part)
    })
}

fn unavailable_mode(value: &str) -> bool {
    let value = value.trim().replace('_', "");
    [
        "percentOfParent",
        "rankAscending",
        "rankDescending",
        "percent",
    ]
    .iter()
    .any(|s| s.eq_ignore_ascii_case(&value))
}

/// Split `Field:function:display` from the right, since a heading may hold
/// colons. Anything unknown stays in the name, which then matches no heading.
fn measure(tuple: &str) -> Result<(&str, Option<Subtotal>, Option<Display>)> {
    let mut calculation = None;
    let mut name = tuple;
    let mut subtotal = None;
    let mut unavailable = false;
    if tuple
        .rsplit_once(':')
        .is_some_and(|(_, last)| unavailable_mode(last))
    {
        unavailable = true;
    }
    // A display mode, then an aggregate, each of them optional.
    if let Some((rest, last)) = name.rsplit_once(':') {
        if let Some(mode) = display(last) {
            calculation = Some(mode);
            name = rest;
        } else if let Some((rest, mode)) = rest.rsplit_once(':') {
            // A caption follows both or is marked by `name=`.
            unavailable |= display(mode).is_some()
                && function(last, "values").is_err()
                && (rest.rsplit(':').next()).is_some_and(|f| function(f, "values").is_ok());
        }
    }
    unavailable |= tuple.split(':').skip(1).any(|part| {
        (part.trim().get(..5)).is_some_and(|start| start.eq_ignore_ascii_case("name="))
    });
    if unavailable {
        return Err(error(
            Code::UnsupportedProperty,
            "unsupported pivot calculation or custom caption",
        )
        .with_property_wire("values"));
    }
    if let Some((rest, last)) = name.rsplit_once(':') {
        subtotal = function(last, "values").ok();
        if subtotal.is_some() || last.trim().is_empty() {
            name = rest;
        }
    }
    Ok((name, subtotal, calculation))
}

/// Whether a key needs the report to be written again.
#[cfg(feature = "xlsx")]
pub(crate) const fn rebuilds(i: usize) -> bool {
    matches!(i, 17..=21 | 33 | 34 | 36..=40)
}

/// The fields and measures of a report as a request.
fn current(report: &Report) -> Create {
    let names = |fields: &[PivotFieldRole]| fields.iter().map(|f| f.field_name.clone()).collect();
    let mut request = Create::default();
    let table = &report.table;
    request.rows = names(&table.row_fields);
    request.cols = names(&table.column_fields);
    request.filters = names(&table.filter_fields);
    for field in &table.data_fields {
        let subtotal = function(aggregate(field.function), "values").unwrap_or(Subtotal::Sum);
        request.values.push((field.field_name.clone(), subtotal));
    }
    request
}

/// Read the properties of a new report, or those that change `present`.
#[inline(never)]
pub(crate) fn parse(
    format: litchi_core::FileFormat,
    props: &Props<'_>,
    add: bool,
    present: Option<&Report>,
) -> Result<Create> {
    read(props, add, present).map_err(|e| named(e, props).with_format(format))
}
fn read(props: &Props<'_>, add: bool, present: Option<&Report>) -> Result<Create> {
    let mut request = present.map(current).unwrap_or_default();
    // What `get` reports stays as it is, whatever the headings hold.
    let kept = |i, new: &str| {
        let old = present.and_then(|report| value(report, i));
        matches!(old, Some(Value::Text(old)) if old == new)
    };
    let change = &mut request.settings;
    let mut values = None;
    let mut mode = None;
    let mut defaults = vec![Subtotal::Sum];
    let mut seen = [false; PROPS.len()];
    for (key, prop) in props.iter() {
        let Some(i) = index(key.as_str(), add) else {
            return Err(error(
                Code::UnsupportedProperty,
                "unknown or read-only pivot property",
            )
            .with_property_wire(key.as_str()));
        };
        let spec = &PROPS[i];
        if std::mem::replace(&mut seen[i], true) {
            return Err(error(Code::InvalidArgument, "duplicate pivot property")
                .with_property_wire(key.as_str()));
        }
        prop.with_coerced(spec.ty, |v| {
            use Scalar::{Bool, Text, Token};
            match (i, v) {
                (0, Some(Text(v))) => change.name = Some(v.to_owned()),
                (1, Some(Text(v))) => change.style.name = Some(v.to_owned()),
                (2, Some(Bool(v))) => change.style.show_row_headers = Some(v),
                (3, Some(Bool(v))) => change.style.show_col_headers = Some(v),
                (4, Some(Bool(v))) => change.style.show_row_stripes = Some(v),
                (5, Some(Bool(v))) => change.style.show_col_stripes = Some(v),
                (6, Some(Bool(v))) => change.style.show_last_column = Some(v),
                (7, Some(Bool(v))) => change.row_grand_totals = Some(v),
                (8, Some(Bool(v))) => change.col_grand_totals = Some(v),
                (9, Some(Text(v))) => change.grand_total_caption = Some(v.to_owned()),
                (10, Some(Token(v))) => {
                    change.layout = Some(match v {
                        "classic" => Layout::Classic,
                        "outline" => Layout::Outline,
                        "tabular" => Layout::Tabular,
                        _ => Layout::Compact,
                    })
                },
                (11, Some(Token(v))) => change.subtotals = Some(v == "on"),
                (12, Some(Bool(v))) => change.blank_rows = Some(v),
                (13, Some(Token(v))) => {
                    change.row_grand_totals = Some(matches!(v, "both" | "rows"));
                    change.col_grand_totals = Some(matches!(v, "both" | "cols"));
                },
                (17..=21, Some(Text(v))) if kept(i, v) => {},
                (17, Some(Text(v))) if add || !v.trim().is_empty() => {
                    request.source = v.to_owned();
                },
                (18..=20, Some(Text(v))) => {
                    let axis = match i {
                        18 => &mut request.rows,
                        19 => &mut request.cols,
                        _ => &mut request.filters,
                    };
                    // Blanks matter only where two headings differ in them.
                    let names = v.split(',').filter(|name| !name.trim().is_empty());
                    *axis = names.map(str::to_owned).collect();
                },
                (21, Some(Text(v))) => values = Some(v.to_owned()),
                (33, Some(Text(v))) => {
                    request.position = Some(
                        litchi_sheet::Cell::from_a1(v.trim())
                            .map_err(|_| invalid("position", "expected an A1 address"))?,
                    )
                },
                (34, Some(Text(v))) => {
                    defaults.clear();
                    for name in v.split(',') {
                        defaults.push(match name.trim() {
                            "" => Subtotal::Sum,
                            name => function(name, "aggregate")?,
                        });
                    }
                },
                (36, Some(Text(v))) => {
                    request.selection.order = Some(if v.trim().is_empty() {
                        Order::Manual
                    } else {
                        ORDERS
                            .iter()
                            .find(|(k, _)| k.eq_ignore_ascii_case(v.trim()))
                            .ok_or_else(|| invalid("sort", "unknown pivot sort order"))?
                            .1
                    });
                },
                (37, Some(Text(""))) if !add => request.selection.clear_top = true,
                (37, Some(Text(v))) => {
                    request.selection.top_n = Some(
                        v.trim()
                            .parse()
                            .ok()
                            .filter(|&n| n > 0)
                            .ok_or_else(|| invalid("topN", "expected a positive integer"))?,
                    )
                },
                (38, Some(Text(v))) => request.selection.label_filter = Some(v.to_owned()),
                (39, Some(Text(v))) => {
                    mode = Some(display(v).ok_or_else(|| {
                        if unavailable_mode(v) {
                            error(Code::UnsupportedProperty, "unsupported pivot display mode")
                        } else {
                            invalid("showDataAs", "unknown pivot display mode")
                        }
                    })?);
                },
                (35, Some(Bool(v))) => request.show_drill = Some(v),
                (40, Some(Bool(v))) => change.merge_labels = Some(v),
                (27, Some(Bool(v))) => change.repeat_labels = Some(v),
                (32, Some(Bool(v))) => change.default_subtotal = Some(v),
                _ => return Err(invalid(spec.name, "the property cannot be cleared")),
            }
            Ok(())
        })
        .map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    let merging = change
        .merge_labels
        .or_else(|| present?.settings.merge_labels)
        == Some(true);
    let repeating = change
        .repeat_labels
        .or_else(|| Some(present?.repeat_labels))
        == Some(true);
    if merging && repeating && (change.merge_labels.is_some() || change.repeat_labels.is_some()) {
        return Err(
            error(Code::UnsupportedProperty, "use merged or repeated labels").with_property_wire(
                if change.merge_labels.is_some() {
                    "mergeLabels"
                } else {
                    "repeatLabels"
                },
            ),
        );
    }
    if seen[13] && (seen[7] || seen[8]) {
        return Err(invalid(
            "grandTotals",
            "use grandTotals or the individual axis flags",
        ));
    }
    if seen[11] && seen[32] {
        return Err(invalid("subtotals", "use subtotals or defaultSubtotal"));
    }

    if add {
        if !seen[17] {
            return Err(missing("source", "a pivot needs a source"));
        }
        if !seen[21] {
            return Err(missing("values", "a pivot needs a value field"));
        }
    }
    // The aggregates line up with the values. The last one also covers the
    // values after it, so that a single one is the default of all.
    let default = |i: usize| defaults[i.min(defaults.len() - 1)];
    if let Some(values) = values {
        request.values.clear();
        for (i, tuple) in values.split(',').enumerate() {
            if tuple.trim().is_empty() {
                continue;
            }
            let (name, subtotal, calculation) = measure(tuple)?;
            request
                .displays
                .push(calculation.or(mode).unwrap_or_default());
            let subtotal = subtotal.unwrap_or_else(|| default(i));
            request.values.push((name.to_owned(), subtotal));
        }
    } else if seen[34] && !seen[21] {
        for (i, (_, subtotal)) in request.values.iter_mut().enumerate() {
            *subtotal = default(i);
        }
    }
    if !add {
        for (key, missing, reason) in [
            (
                "blankRows",
                change.blank_rows == Some(true) && request.rows.is_empty(),
                "blank rows need a row field",
            ),
            (
                "repeatLabels",
                change.repeat_labels == Some(true)
                    && request.rows.is_empty()
                    && request.cols.is_empty(),
                "repeated labels need an axis field",
            ),
            (
                "showDataAs",
                mode.is_some() && request.values.is_empty(),
                "display calculations need a value field",
            ),
        ] {
            if missing {
                return Err(error(Code::UnsupportedProperty, reason).with_property_wire(key));
            }
        }
    }
    if let Some(mode) = mode
        && request.displays.is_empty()
    {
        request.displays.resize(request.values.len(), mode);
    }
    Ok(request)
}

/// The key in the call that names a property. A display mode can also come
/// with a value.
pub(crate) fn spelled<'p>(name: &str, props: &'p Props<'_>) -> Option<&'p str> {
    let find = |name| {
        let i = index(name, true)?;
        let mut keys = props.iter().map(|(key, _)| key.as_str());
        keys.find(|key| index(key, true) == Some(i))
    };
    find(name).or_else(|| find("values").filter(|_| name == "showDataAs"))
}

fn named(e: Error, props: &Props<'_>) -> Error {
    match e.property_wire().and_then(|name| spelled(name, props)) {
        Some(key) => e.with_property_wire(key),
        None => e,
    }
}
